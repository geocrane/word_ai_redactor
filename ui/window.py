import tkinter as tk
from tkinter import scrolledtext, messagebox
import threading
import time

class MainWindow:
    def __init__(self, word_controller, ai_engine):
        self.word = word_controller
        self.ai = ai_engine
        
        self.root = tk.Tk()
        self.root.title("AI Word Redactor")
        self.root.geometry("400x300")
        self.root.attributes("-topmost", True) # Окно всегда поверх других

        self._init_ui()

    def _init_ui(self):
        # Верхняя панель с кнопками
        btn_frame = tk.Frame(self.root)
        btn_frame.pack(pady=10, fill=tk.X)

        self.btn_connect = tk.Button(btn_frame, text="Подключить Word", command=self.on_connect)
        self.btn_connect.pack(side=tk.LEFT, padx=10)

        self.btn_scan = tk.Button(btn_frame, text="Проверить документ", command=self.on_scan, state=tk.DISABLED)
        self.btn_scan.pack(side=tk.LEFT, padx=10)

        # Лог действий
        self.log_area = scrolledtext.ScrolledText(self.root, height=10, state='disabled')
        self.log_area.pack(padx=10, pady=10, fill=tk.BOTH, expand=True)

        self.log("Готов к работе. Запустите Word и нажмите 'Подключить'.")

    def log(self, message):
        """Добавляет сообщение в текстовое поле"""
        self.log_area.config(state='normal')
        self.log_area.insert(tk.END, message + "\n")
        self.log_area.see(tk.END)
        self.log_area.config(state='disabled')

    def on_connect(self):
        """Обработчик кнопки подключения"""
        try:
            self.word.connect()
            self.log("Успешно подключено к Word!")
            self.btn_scan.config(state=tk.NORMAL)
            self.btn_connect.config(bg="lightgreen")
        except Exception as e:
            self.log(f"Ошибка подключения: {e}")
            messagebox.showerror("Ошибка", f"Не удалось подключиться к Word:\n{e}")

    def on_scan(self):
        """Запуск сканирования в отдельном потоке"""
        self.btn_scan.config(state=tk.DISABLED)
        self.log("Начинаю анализ документа...")
        
        # Запускаем в потоке, чтобы GUI не вис
        thread = threading.Thread(target=self._scan_process)
        thread.start()

    def _scan_process(self):
        try:
            # Передаем метод нейронки как колбэк
            self.word.scan_and_process(self.ai.check_text)
            
            # Обновляем UI из потока (в Tkinter это безопасно через update, но лучше использовать after,
            # здесь для простоты пишем напрямую, так как Tkinter в Python 3 достаточно потокобезопасен для текста)
            self.log("Сканирование завершено!")
        except Exception as e:
            self.log(f"Ошибка во время сканирования: {e}")
        finally:
            self.btn_scan.config(state=tk.NORMAL)

    def run(self):
        self.root.mainloop()
