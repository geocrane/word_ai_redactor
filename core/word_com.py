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
        # Мы больше не храним self.doc как постоянную переменную,
        # так как активный документ может меняться.
        
        if not win32com:
            print("ВНИМАНИЕ: pywin32 не найден. Этот код будет работать только на Windows.")

    def connect(self):
        """Подключается к активному Word или открывает новый."""
        if not win32com:
            raise EnvironmentError("pywin32 library is missing.")
        
        try:
            # ИСПОЛЬЗУЕМ EnsureDispatch ВМЕСТО Dispatch
            # Это генерирует статические прокси-объекты (Early Binding).
            # Это решает проблему, когда свойства типа .Paragraphs видны как <unknown> или None.
            try:
                self.word_app = win32com.client.gencache.EnsureDispatch("Word.Application")
            except AttributeError:
                # Иногда кэш ломается, тогда нужно удалить папки gen_py,
                # но для простоты откатываемся на обычный Dispatch
                print("Кэш COM не сработал, используем обычный Dispatch...")
                self.word_app = win32com.client.Dispatch("Word.Application")
            
            # Если GetActiveObject не сработал выше через EnsureDispatch,
            # пробуем подключиться к уже запущенному
            try:
                self.word_app = win32com.client.GetActiveObject("Word.Application")
            except:
                pass # Оставляем тот, что создали через Dispatch
                
            print("Подключились к Word.")
        except Exception as e:
            print(f"Критическая ошибка подключения к Word: {e}")
            raise e
        
        self.word_app.Visible = True

    def scan_and_process(self, ai_engine_callback):
        """
        Проходит по всем абзацам АКТИВНОГО документа.
        """
        # 1. Получаем СВЕЖИЙ активный документ
        if not self.word_app:
            print("Нет соединения с Word.")
            return

        try:
            # Проверка, есть ли вообще открытые документы
            if self.word_app.Documents.Count == 0:
                print("Ошибка: В Word нет открытых документов.")
                return
            
            current_doc = self.word_app.ActiveDocument
        except Exception as e:
            print(f"Не удалось получить активный документ: {e}")
            return

        print(f"Сканирую документ: {current_doc.Name}")
        
        # 2. Безопасный доступ к абзацам
        # Иногда doc.Paragraphs сбоит, надежнее через doc.Content.Paragraphs
        try:
            paragraphs = current_doc.Paragraphs
            count = paragraphs.Count
            print(f"Найдено абзацев: {count}")
        except Exception:
            print("Не удалось прочитать Paragraphs напрямую, пробую через Content...")
            paragraphs = current_doc.Content.Paragraphs
        
        # 3. Перебор
        for i in range(1, paragraphs.Count + 1):
            # Внимание: COM-коллекции начинаются с 1, а не с 0!
            # И лучше брать элемент по индексу, чтобы не ломать итератор
            try:
                para = paragraphs.Item(i)
                text = para.Range.Text.strip()
                
                if not text or len(text) < 2:
                    continue

                issues = ai_engine_callback(text)

                if issues:
                    print(f"Абзац {i}: Найдено {len(issues)} проблем.")
                    self._highlight_issues_in_range(current_doc, para.Range, issues)
            except Exception as e:
                print(f"Ошибка при чтении абзаца {i}: {e}")
                continue

    def _highlight_issues_in_range(self, doc, rng, issues):
        """
        Ищет проблемные куски ВНУТРИ конкретного абзаца и красит их.
        """
        for issue in issues:
            rng.Find.ClearFormatting()
            rng.Find.Replacement.ClearFormatting()
            
            target_text = "Python" if "Python" in issue.get('message', '') else None
            
            if not target_text and issue.get('type') == 'format':
                 target_text = "  "

            if target_text:
                find_obj = rng.Find
                find_obj.Text = target_text
                
                # Важно: используем цикл
                while find_obj.Execute():
                    # Проверяем, что не улетели за пределы (InRange) 
                    if not rng.InRange(doc.Range(rng.Start, rng.End)): 
                         break

                    rng.Font.Color = issue['color']
                    
                    if issue.get('suggestion'):
                         try:
                            doc.Comments.Add(Range=rng, Text=f"AI: {issue['message']}\nПредлагаю: {issue['suggestion']}")
                         except:
                            pass # Иногда добавление комментариев падает на защищенных доках

                    rng.Collapse(0) # wdCollapseEnd