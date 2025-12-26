import sys

# Пытаемся импортировать win32com. Если мы не на Windows, это не сработает.
try:
    import win32com.client
    from win32com.client import constants
except ImportError:
    win32com = None

class WordController:
    def __init__(self):
        self.word_app = None
        self.doc = None
        if not win32com:
            print("ВНИМАНИЕ: pywin32 не найден. Этот код будет работать только на Windows.")

    def connect(self):
        """Подключается к активному Word или открывает новый."""
        if not win32com:
            raise EnvironmentError("pywin32 library is missing.")
        
        try:
            # Пытаемся захватить уже запущенный Word
            self.word_app = win32com.client.GetActiveObject("Word.Application")
            print("Подключились к активному Word.")
        except Exception:
            # Если не вышло, запускаем новый
            print("Word не найден, запускаем новый процесс...")
            self.word_app = win32com.client.Dispatch("Word.Application")
        
        self.word_app.Visible = True
        
        if self.word_app.Documents.Count > 0:
            self.doc = self.word_app.ActiveDocument
        else:
            self.doc = self.word_app.Documents.Add()
            print("Создан новый документ.")

    def scan_and_process(self, ai_engine_callback):
        """
        Проходит по всем абзацам документа и отправляет их в ai_engine.
        ai_engine_callback: функция, которая принимает текст и возвращает список правок.
        """
        if not self.doc:
            print("Ошибка: Документ не выбран.")
            return

        print("Начинаем сканирование документа...")
        
        # Перебираем абзацы. 
        # Используем Paragraphs, так как нейросетям легче работать с предложениями/абзацами.
        # Важно: перебор коллекций COM может быть медленным, для больших доков нужна оптимизация.
        for i, para in enumerate(self.doc.Paragraphs):
            text = para.Range.Text.strip()
            
            # Пропускаем пустые строки
            if not text or len(text) < 2:
                continue

            # Отправляем текст в "нейронку"
            issues = ai_engine_callback(text)

            if issues:
                print(f"Абзац {i+1}: Найдено проблем - {len(issues)}")
                self._highlight_issues_in_range(para.Range, issues)

    def _highlight_issues_in_range(self, rng, issues):
        """
        Ищет проблемные куски ВНУТРИ конкретного абзаца и красит их.
        Используем тот самый надежный метод с Find.Execute и Collapse.
        """
        # Для каждого типа ошибки запускаем поиск внутри переданного Range
        for issue in issues:
            # Сброс настроек поиска для этого Range
            rng.Find.ClearFormatting()
            rng.Find.Replacement.ClearFormatting()
            
            # Что именно мы ищем? 
            # В реальной нейронке мы должны знать 'start' и 'end' ошибки.
            # В нашей заглушке мы просто знаем, что есть слово "Python".
            # Для упрощения сейчас ищем само вхождение текста (если оно есть в issue)
            
            # Если нейронка вернула конкретную подстроку для поиска:
            target_text = "Python" if "Python" in issue.get('message', '') else None
            
            if not target_text and issue.get('type') == 'format':
                 target_text = "  " # Ищем двойные пробелы

            if target_text:
                # Настраиваем поиск ВНУТРИ абзаца
                find_obj = rng.Find
                find_obj.Text = target_text
                
                # Запускаем поиск. Важно: используем копию Range, чтобы не сбить основной цикл
                # Но для простоты pywin32, мы можем работать с Find объекта Range
                
                while find_obj.Execute():
                    # Проверяем, что найденное все еще внутри нашего абзаца 
                    # (иногда Word увлекается и уходит дальше, если не ограничить)
                    if not rng.InRange(self.doc.Range(rng.Start, rng.End)):
                        break

                    # Красим найденное
                    rng.Font.Color = issue['color']
                    
                    # Если есть предложение по замене - добавляем комментарий
                    if issue.get('suggestion'):
                         self.doc.Comments.Add(Range=rng, Text=f"AI: {issue['message']}\nПредлагаю: {issue['suggestion']}")

                    # Схлопываем Range до конца найденного, чтобы искать дальше
                    rng.Collapse(0) # wdCollapseEnd
