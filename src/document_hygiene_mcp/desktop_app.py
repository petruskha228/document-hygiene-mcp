from __future__ import annotations

import json
import tkinter as tk
from datetime import datetime, timezone
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from xml.etree import ElementTree as ET

from .server import DocumentError, MAX_INPUT_BYTES, _audit, _open_package, _text
from .unicode_hygiene import clean_docx_unicode_file, scan_docx_unicode_file

APP_TITLE = "Document Hygiene Assistant"
GROUP_LABELS = {
    "control": "управляющие символы", "format_invisible": "форматирующие / невидимые",
    "line_separator": "разделители строк", "nonstandard_space": "нестандартные пробелы",
    "variation_selector": "вариационные селекторы",
    "default_ignorable_or_filler": "невидимые / заполняющие", "tag_character": "Unicode-теги",
}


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
        return "\n\n".join(paragraphs) if paragraphs else _text(root)


class DesktopApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title(APP_TITLE)
        self.root.geometry("1040x900")
        self.root.minsize(820, 700)
        self.file_path: Path | None = None
        self.payload = ""
        self.mode = tk.StringVar(value="both")
        self.unicode_report = None
        self.findings_by_codepoint = {}

        outer = ttk.Frame(root, padding=16)
        outer.pack(fill="both", expand=True)
        ttk.Label(outer, text=APP_TITLE, font=("Segoe UI", 18, "bold")).pack(anchor="w")
        ttk.Label(outer, text="Локальная проверка DOCX, поиск невидимых Unicode-символов и выборочная очистка.", wraplength=980).pack(anchor="w", pady=(4, 10))

        file_row = ttk.Frame(outer)
        file_row.pack(fill="x", pady=(0, 12))
        ttk.Button(file_row, text="Выбрать DOCX-файл…", command=self.choose_file).pack(side="left")
        self.file_label = ttk.Label(file_row, text="Файл не выбран")
        self.file_label.pack(side="left", padx=12)

        mode_box = ttk.LabelFrame(outer, text="Что подготовить для ChatGPT", padding=10)
        mode_box.pack(fill="x", pady=(0, 12))
        for value, label in (("audit", "Только техническая проверка"), ("text", "Только извлечённый текст"), ("both", "Проверка + полный текст")):
            ttk.Radiobutton(mode_box, text=label, variable=self.mode, value=value).pack(anchor="w", pady=2)


        unicode_box = ttk.LabelFrame(outer, text="Поиск и выборочная очистка Unicode", padding=8)
        unicode_box.pack(fill="both", expand=False, pady=(0, 8))
        unicode_actions = ttk.Frame(unicode_box)
        unicode_actions.pack(fill="x", pady=(0, 5))
        ttk.Button(unicode_actions, text="Сканировать символы", command=self.scan_unicode).pack(side="left")
        self.clean_button = ttk.Button(unicode_actions, text="Удалить выбранные символы → сохранить копию",
                                       command=self.clean_selected_unicode, state="disabled")
        self.clean_button.pack(side="left", padx=8)
        self.unicode_status = ttk.Label(unicode_actions, text="Сначала выберите DOCX и запустите сканирование.",
                                         wraplength=470)
        self.unicode_status.pack(side="left", padx=8, fill="x", expand=True)
        ttk.Label(unicode_box, text="Выделите строки в таблице (Ctrl/Shift). Будут удалены только выбранные коды U+XXXX.",
                  wraplength=970).pack(anchor="w", pady=(0, 4))
        columns = ("codepoint", "name", "group", "count", "risk")
        self.unicode_tree = ttk.Treeview(unicode_box, columns=columns, show="headings", height=6, selectmode="extended")
        for column, heading in (("codepoint", "Код"), ("name", "Название Unicode"), ("group", "Категория"),
                                ("count", "Кол-во"), ("risk", "Риск удаления")):
            self.unicode_tree.heading(column, text=heading)
        self.unicode_tree.column("codepoint", width=95, minwidth=85, stretch=False)
        self.unicode_tree.column("name", width=260, minwidth=180)
        self.unicode_tree.column("group", width=190, minwidth=150)
        self.unicode_tree.column("count", width=65, minwidth=55, anchor="center", stretch=False)
        self.unicode_tree.column("risk", width=105, minwidth=90, stretch=False)
        tree_scroll = ttk.Scrollbar(unicode_box, orient="vertical", command=self.unicode_tree.yview)
        self.unicode_tree.configure(yscrollcommand=tree_scroll.set)
        self.unicode_tree.pack(side="left", fill="x", expand=True)
        tree_scroll.pack(side="left", fill="y")
        self.unicode_tree.bind("<<TreeviewSelect>>", self.show_unicode_context)
        ttk.Label(unicode_box, text="Контекст выбранных находок:").pack(anchor="w", pady=(5, 2))
        self.context_view = tk.Text(unicode_box, height=4, wrap="word", font=("Consolas", 9), state="disabled")
        self.context_view.pack(fill="x")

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
            self._clear_unicode_view()
            self.unicode_status.configure(text="Файл выбран. Нажмите «Сканировать символы».")


    def _set_context(self, value):
        self.context_view.configure(state="normal")
        self.context_view.delete("1.0", "end")
        self.context_view.insert("1.0", value)
        self.context_view.configure(state="disabled")

    def _clear_unicode_view(self):
        for item in self.unicode_tree.get_children():
            self.unicode_tree.delete(item)
        self.findings_by_codepoint.clear()
        self.unicode_report = None
        self.clean_button.configure(state="disabled")
        self._set_context("После сканирования здесь появятся контекстные примеры.")

    def scan_unicode(self):
        if self.file_path is None:
            messagebox.showwarning(APP_TITLE, "Сначала выберите DOCX-файл.")
            return
        try:
            report = scan_docx_unicode_file(self.file_path)
            self.unicode_report = report
            self.findings_by_codepoint = {x["codepoint"]: x for x in report["unicode_findings"]}
            for item in self.unicode_tree.get_children():
                self.unicode_tree.delete(item)
            for x in report["unicode_findings"]:
                self.unicode_tree.insert("", "end", iid=x["codepoint"], values=(
                    x["codepoint"], x["name"], GROUP_LABELS.get(x["group"], x["group"]), x["count"], x["risk"]))
            if report["xml_parse_errors"]:
                failed = ", ".join(x["part"] for x in report["xml_parse_errors"])
                self.unicode_status.configure(text=f"Неполное сканирование: ошибки XML в {failed}. Очистка отключена.")
                self.clean_button.configure(state="disabled")
            elif report["unicode_findings"]:
                self.unicode_status.configure(text=f"Кодовых точек: {len(report['unicode_findings'])}; "
                    f"вхождений: {report['total_occurrences']}; XML-частей: {report['scanned_xml_parts']}.")
                self.clean_button.configure(state="normal")
            else:
                self.unicode_status.configure(text=f"Символы из проверяемых категорий не найдены. "
                    f"XML-частей: {report['scanned_xml_parts']}.")
                self.clean_button.configure(state="disabled")
            self._set_context("Выберите строку, чтобы увидеть части DOCX, расположение и контекст. "
                              "Наличие символа само по себе не доказывает применение ИИ.")
        except Exception as exc:
            self.unicode_status.configure(text=f"Ошибка сканирования: {exc}")
            self.clean_button.configure(state="disabled")
            messagebox.showerror("Не удалось просканировать DOCX", str(exc))

    def show_unicode_context(self, _event=None):
        blocks = []
        for codepoint in self.unicode_tree.selection():
            x = self.findings_by_codepoint.get(codepoint)
            if not x:
                continue
            blocks.append(f"{x['codepoint']} — {x['name']}\nКатегория: {GROUP_LABELS.get(x['group'], x['group'])}; "
                          f"вхождений: {x['count']}; риск: {x['risk']}\n{x['risk_reason']}")
            for sample in x["examples"]:
                blocks.append(f"{sample['part']} · {sample['field']} · позиция {sample['offset']}\n{sample['context']}")
        if blocks:
            self._set_context("\n\n".join(blocks))

    def clean_selected_unicode(self):
        if self.file_path is None or self.unicode_report is None:
            messagebox.showwarning(APP_TITLE, "Сначала просканируйте DOCX.")
            return
        selected = list(self.unicode_tree.selection())
        if not selected:
            messagebox.showwarning(APP_TITLE, "Выделите хотя бы одну кодовую точку.")
            return
        if not self.unicode_report["scan_complete_for_xml"]:
            messagebox.showerror(APP_TITLE, "Очистка запрещена: не все XML-части удалось проверить.")
            return
        lines = [f"{cp} — {self.findings_by_codepoint[cp]['name']} "
                 f"(риск: {self.findings_by_codepoint[cp]['risk']})" for cp in selected]
        preview = "\n".join(lines[:10]) + (f"\n… и ещё {len(lines)-10}" if len(lines) > 10 else "")
        if not messagebox.askyesno("Подтвердите очистку",
            "Удаляются только выбранные кодовые точки из XML-текста и атрибутов.\n\n" + preview +
            "\n\nНекоторые символы нужны для языков, направления письма, типографики и emoji. "
            "Оригинал останется без изменений. Продолжить?"):
            return
        try:
            result = clean_docx_unicode_file(self.file_path, selected)
            status = (f"Копия: {result['cleaned_file']}\nУдалено: "
                      f"{result['removed_from_text_and_tail'] + result['removed_from_attributes']}. "
                      f"Выбранные коды прошли повторную проверку; прочие находки: "
                      f"{result['after']['total_occurrences']}.")
            self.unicode_status.configure(text=status)
            messagebox.showinfo("Очистка завершена и проверена", status)
        except Exception as exc:
            messagebox.showerror("Не удалось очистить документ", str(exc))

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
            unicode_report = scan_docx_unicode_file(self.file_path) if self.mode.get() in ("audit", "both") else None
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
            if unicode_report is not None:
                sections += ["", "## Расширенный отчёт Unicode", "```json", json.dumps(unicode_report, ensure_ascii=False, indent=2), "```"]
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
