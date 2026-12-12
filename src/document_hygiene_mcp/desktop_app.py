from __future__ import annotations

import json
import tkinter as tk
from datetime import datetime, timezone
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from xml.etree import ElementTree as ET

from .server import DocumentError, MAX_INPUT_BYTES, _audit, _open_package, _text

APP_TITLE = "Document Hygiene Assistant"


def extract_main_text(raw: bytes) -> str:
    with _open_package(raw) as package:
        try:
            root = ET.fromstring(package.read("word/document.xml"))
        except ET.ParseError as exc:
            raise DocumentError("Не удалось прочитать основной текст документа Word.") from exc
        paragraphs = []
        for paragraph in root.iter():
            if paragraph.tag.endswith("}p"):
                value = "".join((node.text or "") for node in paragraph.iter() if node.tag.endswith("}t"))
                if value.strip():
                    paragraphs.append(value)
        return "\\n\\n".join(paragraphs) if paragraphs else _text(root)


class DesktopApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("900x700")
        self.root.minsize(720, 540)
        self.file_path: Path | None = None
        self.payload = ""
        self.mode = tk.StringVar(value="both")

        outer = ttk.Frame(root, padding=16)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(outer, text="Локальная проверка DOCX и подготовка данных для передачи в ChatGPT.", wraplength=840).pack(anchor="w", pady=(4, 14))

        file_row = ttk.Frame(outer)
        file_row.pack(fill="x", pady=(0, 12))
        ttk.Button(file_row, text="Выбрать DOCX-файл…", command=self.choose_file).pack(side="left")
        self.file_label = ttk.Label(file_row, text="Файл не выбран")
        self.file_label.pack(side="left", padx=12)

        mode_box = ttk.LabelFrame(outer, text="Что подготовить для ChatGPT", padding=10)
        mode_box.pack(fill="x", pady=(0, 12))
        for value, label in (("audit", "Только техническая проверка"), ("text", "Только извлечённый текст"), ("both", "Проверка + полный текст")):
            ttk.Radiobutton(mode_box, text=label, variable=self.mode, value=value).pack(anchor="w", pady=2)

        actions = ttk.Frame(outer)
        actions.pack(fill="x", pady=(0, 10))
        ttk.Button(actions, text="Сформировать пакет", command=self.generate).pack(side="left")
        self.copy_button = ttk.Button(actions, text="Скопировать для ChatGPT", command=self.copy, state="disabled")
        self.copy_button.pack(side="left", padx=8)
        ttk.Button(actions, text="Сохранить .txt", command=self.save_text).pack(side="left")

        ttk.Label(outer, text="Предварительный просмотр (ничего не отправляется автоматически):").pack(anchor="w")
        self.preview = tk.Text(outer, wrap="word", font=("Consolas", 10), undo=False)
        self.preview.pack(fill="both", expand=True, pady=(6, 8))
        self.preview.insert("1.0", "1. Выберите DOCX-файл.\n2. Выберите режим.\n3. Нажмите «Сформировать пакет».\n4. Просмотрите содержимое и только затем скопируйте его в ChatGPT.")
        self.preview.configure(state="disabled")
        ttk.Label(outer, text="Обработка выполняется на этом компьютере. Программа не отправляет документы в интернет. Копирование в буфер обмена — действие пользователя.", wraplength=840).pack(anchor="w")

    def choose_file(self) -> None:
        selected = filedialog.askopenfilename(title="Выберите документ Word", filetypes=[("Документы Word", "*.docx"), ("Все файлы", "*.*")])
        if selected:
            self.file_path = Path(selected)
            self.file_label.configure(text=self.file_path.name)
            self.payload = ""
            self.copy_button.configure(state="disabled")

    def generate(self) -> None:
        if self.file_path is None:
            messagebox.showwarning(APP_TITLE, "Сначала выберите DOCX-файл.")
            return
        try:
            if self.file_path.suffix.lower() != ".docx" or not self.file_path.is_file():
                raise DocumentError("Выберите существующий файл .docx.")
            if self.file_path.stat().st_size > MAX_INPUT_BYTES:
                raise DocumentError(f"Файл превышает лимит {MAX_INPUT_BYTES // (1024 * 1024)} МБ.")
            raw = self.file_path.read_bytes()
            audit = _audit(raw) if self.mode.get() in ("audit", "both") else None
            extracted = extract_main_text(raw) if self.mode.get() in ("text", "both") else None
            sections = [
                "# Пакет Document Hygiene Assistant",
                f"Файл: {self.file_path.name}",
                f"Режим: {self.mode.get()}",
                f"Создано (UTC): {datetime.now(timezone.utc).isoformat()}",
                "",
                "Инструкция: проанализируй только представленные данные. Не делай выводов об авторстве текста или вероятности использования ИИ.",
            ]
            if audit is not None:
                sections += ["", "## Технический отчёт", "```json", json.dumps(audit, ensure_ascii=False, indent=2), "```"]
            if extracted is not None:
                sections += ["", "## Извлечённый текст документа", extracted]
            self.payload = "\n".join(sections)
            self.preview.configure(state="normal")
            self.preview.delete("1.0", "end")
            self.preview.insert("1.0", self.payload)
            self.preview.configure(state="disabled")
            self.copy_button.configure(state="normal")
        except Exception as exc:
            messagebox.showerror("Не удалось обработать документ", str(exc))

    def copy(self) -> None:
        if not self.payload:
            return
        self.root.clipboard_clear()
        self.root.clipboard_append(self.payload)
        self.root.update()
        messagebox.showinfo(APP_TITLE, "Подготовленный пакет скопирован. Теперь вставьте его в чат ChatGPT.")

    def save_text(self) -> None:
        if not self.payload:
            messagebox.showwarning(APP_TITLE, "Сначала сформируйте пакет.")
            return
        target = filedialog.asksaveasfilename(title="Сохранить подготовленный пакет", defaultextension=".txt", filetypes=[("Текстовый файл", "*.txt")], initialfile=f"{self.file_path.stem if self.file_path else 'document'}-chatgpt-package.txt")
        if target:
            Path(target).write_text(self.payload, encoding="utf-8")
            messagebox.showinfo(APP_TITLE, f"Файл сохранён:\n{target}")


def main() -> None:
    root = tk.Tk()
    try:
        ttk.Style(root).theme_use("vista")
    except tk.TclError:
        pass
    DesktopApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
