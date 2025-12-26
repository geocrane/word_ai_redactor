import sys
import os

# Добавляем текущую директорию в путь поиска модулей, 
# чтобы Python видел пакеты core и ui
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from core.word_com import WordController
from core.ai_engine import AIEngine
from ui.window import MainWindow

def main():
    print("Запуск AI Redactor...")
    
    # 1. Инициализируем компоненты
    word = WordController()
    ai = AIEngine()
    
    # 2. Создаем и запускаем окно
    app = MainWindow(word, ai)
    app.run()

if __name__ == "__main__":
    main()
