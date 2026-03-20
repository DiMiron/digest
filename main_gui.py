import tkinter as tk
from tkinter import messagebox, filedialog
import os
from datetime import datetime
from news_engine import create_digest


def start_process():
    default_name = f"Digest_{datetime.now().strftime('%d_%m_%Y')}.docx"
    save_path = filedialog.asksaveasfilename(
        defaultextension=".docx",
        initialfile=default_name,
        filetypes=[("Word documents", "*.docx")]
    )

    if not save_path: return

    btn_generate.config(state="disabled")
    status_label.config(text="⏳ Збір даних...", fg="blue")
    root.update()

    topics = ['архітектура', 'будівництво', 'ЖКГ', 'урбаністика', 'відбудова']

    try:
        result = create_digest(topics, save_path)
        if result:
            status_label.config(text="✅ Успішно!", fg="blue")
            if messagebox.askyesno("Готово", "Звіт сформовано. Відкрити файл?"):
                os.startfile(save_path)
        else:
            status_label.config(text="❌ Новин не знайдено", fg="orange")
    except Exception as e:
        messagebox.showerror("Помилка", f"Сталася помилка: {e}")
        status_label.config(text="❌ Збій", fg="red")
    finally:
        btn_generate.config(state="normal")


root = tk.Tk()
root.title("News Parser Pro v1.0")
root.geometry("400x280")

tk.Label(root, text="Генератор новинних звітів", font=("Times New Roman", 14, "bold"), pady=20).pack()
btn_generate = tk.Button(root, text="СФОРМУВАТИ WORD ЗВІТ", command=start_process,
                         bg="#00b8c9", fg="white", font=("Times New Roman", 11, "bold"), padx=20, pady=15)
btn_generate.pack()

status_label = tk.Label(root, text="Програма готова до роботи", pady=20, font=("Times New Roman", 9, "italic"))
status_label.pack()

root.mainloop()
