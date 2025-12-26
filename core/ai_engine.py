class AIEngine:
    def __init__(self):
        pass

    def check_text(self, text):
        """
        Анализирует текст и возвращает список проблем.
        Пока это заглушка с простыми правилами.
        """
        issues = []

        # Правило 1: Тестовое слово
        if "Python" in text:
            issues.append({
                "type": "info",
                "message": "Найдено ключевое слово Python. Нейросеть приветствует вас!",
                "suggestion": text.replace("Python", "SUPER-PYTHON"),
                "color": 0x00FFFF  # Желтый (BGR: R=FF, G=FF, B=00 -> 00FFFF)
            })

        # Правило 2: Слишком длинное слово (имитация сложного текста)
        if len(text) > 15 and " " not in text:
            issues.append({
                "type": "warning",
                "message": "Слово слишком длинное, трудно читать.",
                "suggestion": None,
                "color": 0x0000FF  # Красный
            })
            
        # Правило 3: Двойные пробелы
        if "  " in text:
             issues.append({
                "type": "format",
                "message": "Обнаружены двойные пробелы",
                "suggestion": text.replace("  ", " "),
                "color": 0xFF0000  # Синий
            })

        return issues
