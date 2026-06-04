#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import datetime
import tempfile
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText
from dataclasses import dataclass

from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


def russian_pages_word(n):
    try:
        n = int(n)
    except Exception:
        return 'листов'
    if n % 10 == 1 and n % 100 != 11:
        return 'лист'
    if 2 <= n % 10 <= 4 and not (12 <= n % 100 <= 14):
        return 'листа'
    return 'листов'


def insert_paragraph_after(paragraph, text=None, alignment=None, bold=False):
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        run = new_para.add_run(text)
        if bold:
            run.bold = True
    if alignment is not None:
        new_para.alignment = alignment
    return new_para


def insert_paragraph_before(paragraph, text=None, alignment=None, bold=False):
    new_p = OxmlElement('w:p')
    paragraph._p.addprevious(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        run = new_para.add_run(text)
        if bold:
            run.bold = True
    if alignment is not None:
        new_para.alignment = alignment
    return new_para


def remove_paragraph(paragraph):
    p = paragraph._p
    p.getparent().remove(p)


def create_sample_template(path='sample_template.docx'):
    doc = Document()
    doc.add_heading('Письмо (шаблон)', level=1)
    doc.add_paragraph('{RECIPIENT_POST}')
    doc.add_paragraph('{RECIPIENT_NAME}')
    doc.add_paragraph('')
    doc.add_paragraph('Тема: {LETTER_SUBJECT}')
    doc.add_paragraph('Дата: {DATE}')
    doc.add_paragraph('')
    doc.add_paragraph('{LETTER_BODY}')
    doc.add_paragraph('')
    doc.add_paragraph('{APP_LIST}')
    doc.add_paragraph('')
    doc.add_paragraph('С уважением,')
    doc.add_paragraph('{SENDER_NAME}')
    doc.add_paragraph('{SIGNATURE}')
    section = doc.sections[0]
    header = section.header
    header_para = header.add_paragraph()
    header_para.text = 'Шапка: {RECIPIENT_NAME}'
    doc.save(path)
    return path


@dataclass
class Attachment:
    title: str
    text: str
    pages: str = ''


class DocxApp:
    def __init__(self, root):
        self.root = root
        self.root.title('Docx Placeholder Replacer')
        self.template_path = os.path.join(os.getcwd(), 'template.docx')
        self.attachments: list[Attachment] = []
        self._preview_after_id = None

        # Variables
        self.recipient_post_var = tk.StringVar()
        self.recipient_name_var = tk.StringVar()
        self.sender_name_var = tk.StringVar()
        self.sender_post_var = tk.StringVar()
        self.subject_var = tk.StringVar()
        self.date_var = tk.StringVar(value=datetime.date.today().strftime('%d.%m.%Y'))
        self.signature_var = tk.StringVar()

        self.create_widgets()
        self.update_preview()

    def create_widgets(self):
        paned = ttk.PanedWindow(self.root, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True)

        left = ttk.Frame(paned)
        right = ttk.Frame(paned, width=400)
        paned.add(left, weight=1)
        paned.add(right, weight=1)

        # Recipient
        rec_frame = ttk.LabelFrame(left, text='Получатель')
        rec_frame.pack(fill=tk.X, padx=8, pady=6)
        ttk.Label(rec_frame, text='Должность:').grid(row=0, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(rec_frame, textvariable=self.recipient_post_var).grid(row=0, column=1, sticky=tk.EW, padx=4)
        ttk.Label(rec_frame, text='ФИО:').grid(row=1, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(rec_frame, textvariable=self.recipient_name_var).grid(row=1, column=1, sticky=tk.EW, padx=4)
        rec_frame.columnconfigure(1, weight=1)

        # Sender
        snd_frame = ttk.LabelFrame(left, text='Отправитель')
        snd_frame.pack(fill=tk.X, padx=8, pady=6)
        ttk.Label(snd_frame, text='ФИО:').grid(row=0, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(snd_frame, textvariable=self.sender_name_var).grid(row=0, column=1, sticky=tk.EW, padx=4)
        ttk.Label(snd_frame, text='Должность:').grid(row=1, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(snd_frame, textvariable=self.sender_post_var).grid(row=1, column=1, sticky=tk.EW, padx=4)
        snd_frame.columnconfigure(1, weight=1)

        # Letter
        letter_frame = ttk.LabelFrame(left, text='Письмо')
        letter_frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)
        ttk.Label(letter_frame, text='Тема:').grid(row=0, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(letter_frame, textvariable=self.subject_var).grid(row=0, column=1, sticky=tk.EW, padx=4)
        ttk.Label(letter_frame, text='Дата:').grid(row=1, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(letter_frame, textvariable=self.date_var).grid(row=1, column=1, sticky=tk.W, padx=4)

        ttk.Label(letter_frame, text='Текст письма:').grid(row=2, column=0, sticky=tk.NW, padx=4, pady=4)
        self.body_text = tk.Text(letter_frame, height=12, wrap=tk.WORD)
        self.body_text.grid(row=2, column=1, sticky=tk.NSEW, padx=4, pady=4)
        self.body_text.bind('<KeyRelease>', lambda e: self.schedule_preview_update())

        ttk.Label(letter_frame, text='Подпись (текст):').grid(row=3, column=0, sticky=tk.W, padx=4, pady=2)
        ttk.Entry(letter_frame, textvariable=self.signature_var).grid(row=3, column=1, sticky=tk.EW, padx=4)
        letter_frame.columnconfigure(1, weight=1)

        # Attachments
        apps_frame = ttk.LabelFrame(left, text='Приложения')
        apps_frame.pack(fill=tk.BOTH, expand=False, padx=8, pady=6)
        self.apps_listbox = tk.Listbox(apps_frame, height=6)
        self.apps_listbox.grid(row=0, column=0, rowspan=4, sticky=tk.NSEW, padx=4, pady=4)
        apps_frame.columnconfigure(0, weight=1)
        sb = ttk.Scrollbar(apps_frame, command=self.apps_listbox.yview)
        sb.grid(row=0, column=1, rowspan=4, sticky=tk.NS)
        self.apps_listbox.config(yscrollcommand=sb.set)

        ttk.Button(apps_frame, text='Добавить', command=self.add_attachment).grid(row=0, column=2, padx=4, pady=2)
        ttk.Button(apps_frame, text='Редактировать', command=self.edit_attachment).grid(row=1, column=2, padx=4, pady=2)
        ttk.Button(apps_frame, text='Удалить', command=self.remove_attachment).grid(row=2, column=2, padx=4, pady=2)

        # Bottom buttons
        btns = ttk.Frame(left)
        btns.pack(fill=tk.X, padx=8, pady=6)
        ttk.Button(btns, text='Создать пример шаблона', command=self.create_sample_template).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text='Выбрать шаблон...', command=self.browse_template).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text='Сгенерировать документ', command=self.on_generate).pack(side=tk.RIGHT, padx=4)

        # Preview
        preview_lbl = ttk.Label(right, text='Предпросмотр')
        preview_lbl.pack(anchor=tk.W, padx=8, pady=(8, 0))
        self.preview_text = tk.Text(right, wrap=tk.WORD, state='disabled')
        self.preview_text.pack(fill=tk.BOTH, expand=True, padx=8, pady=8)

        # Traces
        for var in (self.recipient_post_var, self.recipient_name_var, self.sender_name_var, self.subject_var, self.signature_var, self.date_var):
            var.trace_add('write', lambda *a: self.schedule_preview_update())

    def schedule_preview_update(self, delay=300):
        if self._preview_after_id:
            self.root.after_cancel(self._preview_after_id)
        self._preview_after_id = self.root.after(delay, self.update_preview)

    def update_preview(self):
        text = self.build_preview_text()
        self.preview_text.config(state='normal')
        self.preview_text.delete('1.0', tk.END)
        self.preview_text.insert(tk.END, text)
        self.preview_text.config(state='disabled')

    def build_preview_text(self) -> str:
        lines = []
        if self.recipient_post_var.get():
            lines.append(self.recipient_post_var.get())
        if self.recipient_name_var.get():
            lines.append(self.recipient_name_var.get())
        lines.append('')
        if self.subject_var.get():
            lines.append('Тема: ' + self.subject_var.get())
        if self.date_var.get():
            lines.append('Дата: ' + self.date_var.get())
        lines.append('')
        body = self.body_text.get('1.0', tk.END).strip()
        lines.append(body)
        lines.append('')

        if self.attachments:
            lines.append('Перечень приложений:')
            for i, a in enumerate(self.attachments, start=1):
                label = 'Приложение' if len(self.attachments) == 1 else f'Приложение {i}'
                pages = f' ({a.pages} л.)' if a.pages else ''
                lines.append(f'{label}: {a.title}{pages}')
            lines.append('')
            for i, a in enumerate(self.attachments, start=1):
                label = 'Приложение' if len(self.attachments) == 1 else f'Приложение {i}'
                lines.append(f'{label} — {a.title}')
                lines.append(a.text)
                lines.append('')

        if self.signature_var.get():
            lines.append('С уважением,')
            lines.append(self.signature_var.get())

        return '\n'.join(lines)

    def add_attachment(self):
        self._open_attachment_editor()

    def edit_attachment(self):
        sel = self.apps_listbox.curselection()
        if not sel:
            messagebox.showwarning('Редактирование', 'Сначала выберите приложение в списке')
            return
        idx = sel[0]
        self._open_attachment_editor(self.attachments[idx], idx)

    def remove_attachment(self):
        sel = self.apps_listbox.curselection()
        if not sel:
            return
        idx = sel[0]
        del self.attachments[idx]
        self.refresh_attachments_list()
        self.schedule_preview_update()

    def _open_attachment_editor(self, attachment: Attachment | None = None, index: int | None = None):
        win = tk.Toplevel(self.root)
        win.transient(self.root)
        win.grab_set()
        win.title('Приложение')

        title_var = tk.StringVar(value=attachment.title if attachment else '')
        pages_var = tk.StringVar(value=attachment.pages if attachment else '')
        ttk.Label(win, text='Заголовок:').grid(row=0, column=0, sticky=tk.W, padx=4, pady=4)
        ttk.Entry(win, textvariable=title_var, width=60).grid(row=0, column=1, sticky=tk.EW, padx=4)
        ttk.Label(win, text='Листов (необязательно):').grid(row=1, column=0, sticky=tk.W, padx=4, pady=4)
        ttk.Entry(win, textvariable=pages_var).grid(row=1, column=1, sticky=tk.W, padx=4)
        ttk.Label(win, text='Текст приложения:').grid(row=2, column=0, sticky=tk.NW, padx=4, pady=4)
        text_widget = tk.Text(win, height=12, width=60, wrap=tk.WORD)
        text_widget.grid(row=2, column=1, sticky=tk.EW, padx=4, pady=4)
        if attachment:
            text_widget.insert('1.0', attachment.text)

        def on_ok():
            title = title_var.get().strip()
            text = text_widget.get('1.0', tk.END).rstrip()
            pages = pages_var.get().strip()
            if not title:
                messagebox.showwarning('Приложение', 'Задайте заголовок приложения')
                return
            new_app = Attachment(title=title, text=text, pages=pages)
            if index is None:
                self.attachments.append(new_app)
            else:
                self.attachments[index] = new_app
            self.refresh_attachments_list()
            self.schedule_preview_update()
            win.destroy()

        btns = ttk.Frame(win)
        btns.grid(row=3, column=1, sticky=tk.E, pady=6)
        ttk.Button(btns, text='OK', command=on_ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(btns, text='Отмена', command=win.destroy).pack(side=tk.LEFT)

    def refresh_attachments_list(self):
        self.apps_listbox.delete(0, tk.END)
        for i, a in enumerate(self.attachments, start=1):
            prefix = '' if len(self.attachments) == 1 else f'{i}. '
            self.apps_listbox.insert(tk.END, f'{prefix}{a.title}')

    def browse_template(self):
        path = filedialog.askopenfilename(title='Выберите шаблон .docx', filetypes=[('Word', '*.docx')])
        if path:
            self.template_path = path

    def create_sample_template(self):
        p = filedialog.asksaveasfilename(defaultextension='.docx', initialfile='template.docx', filetypes=[('Word', '*.docx')])
        if not p:
            return
        create_sample_template(p)
        self.template_path = p
        messagebox.showinfo('Шаблон создан', f'Шаблон создан: {p}')

    def on_generate(self):
        if not self.subject_var.get().strip():
            messagebox.showwarning('Валидация', 'Поле "Тема" обязательно для заполнения')
            return
        out_path = filedialog.asksaveasfilename(defaultextension='.docx', filetypes=[('Word', '*.docx')])
        if not out_path:
            return
        try:
            self.generate_document(out_path)
            messagebox.showinfo('Готово', f'Файл сохранён: {out_path}')
        except Exception as e:
            messagebox.showerror('Ошибка', f'Не удалось создать документ:\n{e}')

    def generate_document(self, out_path):
        if not os.path.exists(self.template_path):
            if messagebox.askyesno('Шаблон не найден', 'Шаблон не найден. Создать примерный шаблон?'):
                tmp = os.path.join(tempfile.gettempdir(), 'lr_filp_sample_template.docx')
                create_sample_template(tmp)
                self.template_path = tmp
            else:
                raise FileNotFoundError('Шаблон не найден')

        doc = Document(self.template_path)

        replacements = {
            '{RECIPIENT_POST}': self.recipient_post_var.get(),
            '{RECIPIENT_NAME}': self.recipient_name_var.get(),
            '{SENDER_NAME}': self.sender_name_var.get(),
            '{SENDER_POST}': self.sender_post_var.get(),
            '{LETTER_SUBJECT}': self.subject_var.get(),
            '{LETTER_BODY}': self.body_text.get('1.0', tk.END).strip(),
            '{DATE}': self.date_var.get(),
            '{SIGNATURE}': self.signature_var.get(),
        }

        if self.attachments:
            app_lines = []
            for i, a in enumerate(self.attachments, start=1):
                label = 'Приложение' if len(self.attachments) == 1 else f'Приложение {i}'
                pages = f' ({a.pages} л.)' if a.pages else ''
                app_lines.append(f'{label}: {a.title}{pages}')
            replacements['{APP_LIST}'] = '\n'.join(app_lines)
        else:
            replacements['{APP_LIST}'] = ''

        def replace_in_paragraph(paragraph):
            full = ''.join(run.text for run in paragraph.runs)
            new = full
            for k, v in replacements.items():
                if k in new:
                    new = new.replace(k, v)
            if new != full:
                if paragraph.runs:
                    paragraph.runs[0].text = new
                    for r in paragraph.runs[1:]:
                        r.text = ''
                else:
                    paragraph.add_run(new)

        def replace_in_table(table):
            for row in table.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_in_paragraph(p)

        for p in doc.paragraphs:
            replace_in_paragraph(p)
        for t in doc.tables:
            replace_in_table(t)

        for section in doc.sections:
            header = section.header
            for p in header.paragraphs:
                replace_in_paragraph(p)
            for t in header.tables:
                replace_in_table(t)
            footer = section.footer
            for p in footer.paragraphs:
                replace_in_paragraph(p)
            for t in footer.tables:
                replace_in_table(t)

        if self.attachments:
            doc.add_page_break()
            for i, a in enumerate(self.attachments, start=1):
                label = 'Приложение' if len(self.attachments) == 1 else f'Приложение {i}'
                p_label = doc.add_paragraph(label)
                p_label.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT

                p_title = doc.add_paragraph(a.title)
                p_title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
                if p_title.runs:
                    p_title.runs[0].bold = True

                for line in a.text.splitlines():
                    doc.add_paragraph(line)

                if i != len(self.attachments):
                    doc.add_page_break()

        doc.save(out_path)


def main():
    root = tk.Tk()
    root.geometry('1000x700')
    app = DocxApp(root)
    root.mainloop()


if __name__ == '__main__':
    main()
#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Docx Placeholder Replacer — Tkinter GUI

Features:
- Form inputs for recipient, sender, subject, body, signature
- Add/Edit/Remove attachments (title, pages, text)
- Create a sample .docx template
- Replace placeholders in body, tables, headers and footers
- Insert attachments list and full attachments content into the document
- Live preview in the right pane

Placeholders used in templates:
  {RECIPIENT_POST}, {RECIPIENT_NAME}, {LETTER_SUBJECT}, {DATE}, {LETTER_BODY},
  {SENDER_NAME}, {SIGNATURE}, {ATTACHMENTS_LIST}, {ATTACHMENTS_CONTENT}, {APP_LIST}

Run: python app.py
Requires: python-docx
"""

import os
import datetime
import tempfile
from dataclasses import dataclass
from typing import List, Optional
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from tkinter.scrolledtext import ScrolledText

from docx import Document
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT
from docx.oxml import OxmlElement
from docx.text.paragraph import Paragraph


def russian_pages_word(n: int) -> str:
    n = int(n)
    if n % 10 == 1 and n % 100 != 11:
        return 'лист'
    if 2 <= n % 10 <= 4 and not (12 <= n % 100 <= 14):
        return 'листа'
    return 'листов'


def create_sample_template(path: str):
    doc = Document()
    doc.add_heading('Письмо (шаблон)', level=1)
    doc.add_paragraph('{RECIPIENT_POST}')
    doc.add_paragraph('{RECIPIENT_NAME}')
    doc.add_paragraph('')
    doc.add_paragraph('Тема: {LETTER_SUBJECT}')
    doc.add_paragraph('Дата: {DATE}')
    doc.add_paragraph('')
    doc.add_paragraph('{LETTER_BODY}')
    doc.add_paragraph('')
    doc.add_paragraph('{ATTACHMENTS_LIST}')
    doc.add_paragraph('')
    doc.add_paragraph('С уважением,')
    doc.add_paragraph('{SENDER_NAME}')
    doc.add_paragraph('{SIGNATURE}')
    doc.add_paragraph('')
    doc.add_paragraph('{ATTACHMENTS_CONTENT}')
    doc.save(path)
    return path


def insert_paragraph_after(paragraph: Paragraph, text: Optional[str] = None, alignment: Optional[int] = None, bold: bool = False) -> Paragraph:
    new_p = OxmlElement('w:p')
    paragraph._p.addnext(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        run = new_para.add_run(text)
        run.bold = bold
    if alignment is not None:
        new_para.alignment = alignment
    return new_para


def insert_paragraph_before(paragraph: Paragraph, text: Optional[str] = None, alignment: Optional[int] = None, bold: bool = False) -> Paragraph:
    new_p = OxmlElement('w:p')
    paragraph._p.addprevious(new_p)
    new_para = Paragraph(new_p, paragraph._parent)
    if text:
        run = new_para.add_run(text)
        run.bold = bold
    if alignment is not None:
        new_para.alignment = alignment
    return new_para


def remove_paragraph(paragraph: Paragraph):
    p = paragraph._p
    parent = p.getparent()
    if parent is not None:
        parent.remove(p)


def replace_placeholders_in_paragraph(paragraph: Paragraph, mapping: dict):
    text = paragraph.text
    new_text = text
    for k, v in mapping.items():
        if k in new_text:
            new_text = new_text.replace(k, v)
    if new_text != text:
        # simple replacement — this will reset runs/formatting in the paragraph
        paragraph.text = new_text


def replace_placeholders_doc(doc: Document, mapping: dict):
    for p in list(doc.paragraphs):
        replace_placeholders_in_paragraph(p, mapping)

    for tbl in doc.tables:
        for row in tbl.rows:
            for cell in row.cells:
                for p in cell.paragraphs:
                    replace_placeholders_in_paragraph(p, mapping)

    for section in doc.sections:
        header = section.header
        for p in header.paragraphs:
            replace_placeholders_in_paragraph(p, mapping)
        for t in header.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_placeholders_in_paragraph(p, mapping)

        footer = section.footer
        for p in footer.paragraphs:
            replace_placeholders_in_paragraph(p, mapping)
        for t in footer.tables:
            for row in t.rows:
                for cell in row.cells:
                    for p in cell.paragraphs:
                        replace_placeholders_in_paragraph(p, mapping)


@dataclass
class Attachment:
    title: str
    text: str
    pages: str = ''


def insert_attachments_list(doc: Document, attachments: List[Attachment]):
    if not attachments:
        # remove placeholder if exists
        for p in list(doc.paragraphs):
            if '{ATTACHMENTS_LIST}' in p.text or '{APP_LIST}' in p.text:
                remove_paragraph(p)
        return

    placeholders = ('{ATTACHMENTS_LIST}', '{APP_LIST}', '{ATTACHMENTS}')
    placed = False
    for p in list(doc.paragraphs):
        if any(ph in p.text for ph in placeholders):
            cur = p
            for idx, a in enumerate(attachments, start=1):
                label = 'Приложение' if len(attachments) == 1 else f'Приложение {idx}'
                p_label = insert_paragraph_after(cur, text=label, alignment=WD_PARAGRAPH_ALIGNMENT.RIGHT)
                p_title = insert_paragraph_after(p_label, text=a.title, alignment=WD_PARAGRAPH_ALIGNMENT.CENTER, bold=True)
                if a.pages:
                    try:
                        pn = int(a.pages)
                        p_title.add_run(f' ({pn} {russian_pages_word(pn)})')
                    except Exception:
                        p_title.add_run(f' ({a.pages})')
                cur = p_title
            remove_paragraph(p)
            placed = True
            break

    if not placed:
        # try to put before signature
        for p in list(doc.paragraphs):
            if '{SIGNATURE}' in p.text:
                cur = p
                for idx, a in enumerate(attachments, start=1):
                    label = 'Приложение' if len(attachments) == 1 else f'Приложение {idx}'
                    p_label = insert_paragraph_before(cur, text=label, alignment=WD_PARAGRAPH_ALIGNMENT.RIGHT)
                    p_title = insert_paragraph_before(p_label, text=a.title, alignment=WD_PARAGRAPH_ALIGNMENT.CENTER, bold=True)
                    if a.pages:
                        try:
                            pn = int(a.pages)
                            p_title.add_run(f' ({pn} {russian_pages_word(pn)})')
                        except Exception:
                            p_title.add_run(f' ({a.pages})')
                    cur = p_title
                placed = True
                break

    if not placed:
        # append at end
        for idx, a in enumerate(attachments, start=1):
            label = 'Приложение' if len(attachments) == 1 else f'Приложение {idx}'
            p_label = doc.add_paragraph(label)
            p_label.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
            p_title = doc.add_paragraph(a.title)
            p_title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            if p_title.runs:
                p_title.runs[0].bold = True
            if a.pages:
                try:
                    pn = int(a.pages)
                    p_title.add_run(f' ({pn} {russian_pages_word(pn)})')
                except Exception:
                    p_title.add_run(f' ({a.pages})')


def insert_attachments_content(doc: Document, attachments: List[Attachment]):
    if not attachments:
        for p in list(doc.paragraphs):
            if '{ATTACHMENTS_CONTENT}' in p.text or '{APP_CONTENT}' in p.text:
                remove_paragraph(p)
        return

    placeholders = ('{ATTACHMENTS_CONTENT}', '{APP_CONTENT}')
    placed = False
    for p in list(doc.paragraphs):
        if any(ph in p.text for ph in placeholders):
            cur = p
            for idx, a in enumerate(attachments, start=1):
                label = 'Приложение' if len(attachments) == 1 else f'Приложение {idx}'
                p_label = insert_paragraph_after(cur, text=label, alignment=WD_PARAGRAPH_ALIGNMENT.RIGHT)
                p_title = insert_paragraph_after(p_label, text=a.title, alignment=WD_PARAGRAPH_ALIGNMENT.CENTER, bold=True)
                # body
                for line in a.text.splitlines():
                    cur = insert_paragraph_after(p_title, text=line)
                    p_title = cur
            remove_paragraph(p)
            placed = True
            break

    if not placed:
        # append at end
        for idx, a in enumerate(attachments, start=1):
            label = 'Приложение' if len(attachments) == 1 else f'Приложение {idx}'
            p_label = doc.add_paragraph(label)
            p_label.alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
            p_title = doc.add_paragraph(a.title)
            p_title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
            if p_title.runs:
                p_title.runs[0].bold = True
            for line in a.text.splitlines():
                doc.add_paragraph(line)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Docx Placeholder Replacer')
        self.geometry('1000x700')
        self.template_path: Optional[str] = None
        self.attachments: List[Attachment] = []
        self._preview_after = None
        self._build_ui()
        self.update_preview()

    def _build_ui(self):
        top = ttk.Frame(self)
        top.pack(fill=tk.X, padx=8, pady=6)

        ttk.Button(top, text='Create sample template', command=self._create_sample).pack(side=tk.LEFT)
        ttk.Button(top, text='Load template', command=self._load_template).pack(side=tk.LEFT, padx=6)
        self.lbl_tpl = ttk.Label(top, text='Template: (not selected)')
        self.lbl_tpl.pack(side=tk.LEFT, padx=8)

        paned = ttk.Panedwindow(self, orient=tk.HORIZONTAL)
        paned.pack(fill=tk.BOTH, expand=True, padx=8, pady=6)

        left = ttk.Frame(paned)
        right = ttk.Frame(paned)
        paned.add(left, weight=3)
        paned.add(right, weight=2)

        # Recipient/Sender
        info = ttk.Frame(left)
        info.pack(fill=tk.X)

        rec = ttk.LabelFrame(info, text='Получатель')
        rec.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(0, 6))
        ttk.Label(rec, text='Должность:').pack(anchor=tk.W)
        self.e_rec_post = ttk.Entry(rec)
        self.e_rec_post.pack(fill=tk.X)
        ttk.Label(rec, text='ФИО:').pack(anchor=tk.W)
        self.e_rec_name = ttk.Entry(rec)
        self.e_rec_name.pack(fill=tk.X)

        snd = ttk.LabelFrame(info, text='Отправитель')
        snd.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ttk.Label(snd, text='ФИО:').pack(anchor=tk.W)
        self.e_snd_name = ttk.Entry(snd)
        self.e_snd_name.pack(fill=tk.X)
        ttk.Label(snd, text='Должность:').pack(anchor=tk.W)
        self.e_snd_post = ttk.Entry(snd)
        self.e_snd_post.pack(fill=tk.X)

        # Letter
        letter = ttk.LabelFrame(left, text='Тело письма')
        letter.pack(fill=tk.BOTH, expand=True, pady=(8, 0))
        ttk.Label(letter, text='Тема (обязательно):').pack(anchor=tk.W)
        self.e_subject = ttk.Entry(letter)
        self.e_subject.pack(fill=tk.X)
        ttk.Label(letter, text='Текст письма:').pack(anchor=tk.W, pady=(6, 0))
        self.t_body = ScrolledText(letter, height=12)
        self.t_body.pack(fill=tk.BOTH, expand=True)
        ttk.Label(letter, text='Подпись:').pack(anchor=tk.W, pady=(6, 0))
        self.e_signature = ttk.Entry(letter)
        self.e_signature.pack(fill=tk.X)

        # Attachments
        attach = ttk.LabelFrame(left, text='Приложения')
        attach.pack(fill=tk.BOTH, expand=False, pady=(8, 0))
        left_a = ttk.Frame(attach)
        left_a.pack(side=tk.LEFT, fill=tk.Y, padx=(0, 6))
        self.lb_attachments = tk.Listbox(left_a, width=30, height=8)
        self.lb_attachments.pack(side=tk.LEFT, fill=tk.Y)
        self.lb_attachments.bind('<Double-Button-1>', lambda e: self._edit_attachment())
        btns = ttk.Frame(left_a)
        btns.pack(side=tk.LEFT, padx=6)
        ttk.Button(btns, text='Add', command=self._add_attachment).pack(fill=tk.X)
        ttk.Button(btns, text='Edit', command=self._edit_attachment).pack(fill=tk.X, pady=4)
        ttk.Button(btns, text='Remove', command=self._remove_attachment).pack(fill=tk.X)
        ttk.Button(btns, text='Clear', command=self._clear_attachments).pack(fill=tk.X, pady=4)

        # quick editor on the right of attach frame
        right_a = ttk.Frame(attach)
        right_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        ttk.Label(right_a, text='Заголовок:').pack(anchor=tk.W)
        self.e_att_title = ttk.Entry(right_a)
        self.e_att_title.pack(fill=tk.X)
        ttk.Label(right_a, text='Листов (опционально):').pack(anchor=tk.W, pady=(6, 0))
        self.e_att_pages = ttk.Entry(right_a)
        self.e_att_pages.pack(fill=tk.X)
        ttk.Label(right_a, text='Текст приложения:').pack(anchor=tk.W, pady=(6, 0))
        self.t_att_text = ScrolledText(right_a, height=8)
        self.t_att_text.pack(fill=tk.BOTH, expand=True)
        ttk.Button(right_a, text='Add from editor', command=self._add_from_quick_editor).pack(pady=6)

        # actions
        actions = ttk.Frame(self)
        actions.pack(fill=tk.X, padx=8, pady=6)
        ttk.Button(actions, text='Generate document', command=self._generate).pack(side=tk.LEFT)

        # Preview
        ttk.Label(right, text='Preview').pack(anchor=tk.W)
        self.preview = ScrolledText(right, state='disabled')
        self.preview.pack(fill=tk.BOTH, expand=True, padx=6, pady=(4, 0))

        # Bind changes for live preview
        for w in (self.e_rec_post, self.e_rec_name, self.e_snd_name, self.e_snd_post, self.e_subject, self.e_signature):
            w.bind('<KeyRelease>', lambda e: self._schedule_preview())
        self.t_body.bind('<KeyRelease>', lambda e: self._schedule_preview())
        self.e_att_title.bind('<KeyRelease>', lambda e: self._schedule_preview())
        self.e_att_pages.bind('<KeyRelease>', lambda e: self._schedule_preview())
        self.t_att_text.bind('<KeyRelease>', lambda e: self._schedule_preview())

    def _schedule_preview(self, delay: int = 250):
        if self._preview_after:
            self.after_cancel(self._preview_after)
        self._preview_after = self.after(delay, self.update_preview)

    def update_preview(self):
        parts = []
        rp = self.e_rec_post.get().strip()
        rn = self.e_rec_name.get().strip()
        if rp:
            parts.append(rp)
        if rn:
            parts.append(rn)
        parts.append('')
        subj = self.e_subject.get().strip()
        parts.append(f'Тема: {subj}')
        parts.append('')
        parts.append(self.t_body.get('1.0', 'end').strip())
        parts.append('')
        if self.attachments:
            parts.append('Приложения:')
            for i, a in enumerate(self.attachments, start=1):
                label = 'Приложение' if len(self.attachments) == 1 else f'Приложение {i}'
                pages = f' ({a.pages} {russian_pages_word(int(a.pages))})' if a.pages.isdigit() else (f' ({a.pages})' if a.pages else '')
                parts.append(f'  {label}: {a.title}{pages}')
        parts.append('')
        if self.e_snd_name.get().strip() or self.e_snd_post.get().strip():
            parts.append(self.e_snd_name.get().strip())
            parts.append(self.e_snd_post.get().strip())

        preview_text = '\n'.join([p for p in parts if p is not None])
        self.preview.configure(state='normal')
        self.preview.delete('1.0', 'end')
        self.preview.insert('1.0', preview_text)
        self.preview.configure(state='disabled')

    def _create_sample(self):
        path = filedialog.asksaveasfilename(defaultextension='.docx', initialfile='sample_template.docx', filetypes=[('Word Document', '*.docx')])
        if not path:
            return
        create_sample_template(path)
        self.template_path = path
        self.lbl_tpl.config(text=f'Template: {os.path.basename(path)}')
        messagebox.showinfo('Done', f'Sample template created: {path}')

    def _load_template(self):
        path = filedialog.askopenfilename(filetypes=[('Word Document', '*.docx')])
        if not path:
            return
        self.template_path = path
        self.lbl_tpl.config(text=f'Template: {os.path.basename(path)}')

    def _add_from_quick_editor(self):
        title = self.e_att_title.get().strip()
        pages = self.e_att_pages.get().strip()
        text = self.t_att_text.get('1.0', 'end').strip()
        if not title:
            messagebox.showwarning('Validation', 'Заголовок приложения не может быть пустым')
            return
        self.attachments.append(Attachment(title=title, pages=pages, text=text))
        self.lb_attachments.insert('end', title)
        self.e_att_title.delete(0, 'end')
        self.e_att_pages.delete(0, 'end')
        self.t_att_text.delete('1.0', 'end')
        self._schedule_preview()

    def _add_attachment(self):
        self._open_attachment_editor()

    def _edit_attachment(self):
        sel = self.lb_attachments.curselection()
        if not sel:
            messagebox.showinfo('Edit', 'Choose an attachment to edit (double-click or select+Edit)')
            return
        idx = sel[0]
        self._open_attachment_editor(self.attachments[idx], idx)

    def _remove_attachment(self):
        sel = self.lb_attachments.curselection()
        if not sel:
            return
        idx = sel[0]
        del self.attachments[idx]
        self.lb_attachments.delete(idx)
        self._schedule_preview()

    def _clear_attachments(self):
        self.attachments.clear()
        self.lb_attachments.delete(0, 'end')
        self._schedule_preview()

    def _open_attachment_editor(self, attachment: Optional[Attachment] = None, index: Optional[int] = None):
        win = tk.Toplevel(self)
        win.transient(self)
        win.grab_set()
        win.title('Attachment')
        ttk.Label(win, text='Title:').grid(row=0, column=0, sticky=tk.W, padx=4, pady=4)
        title_var = tk.StringVar(value=attachment.title if attachment else '')
        ttk.Entry(win, textvariable=title_var, width=60).grid(row=0, column=1, padx=4, pady=4)
        ttk.Label(win, text='Pages (optional):').grid(row=1, column=0, sticky=tk.W, padx=4)
        pages_var = tk.StringVar(value=attachment.pages if attachment else '')
        ttk.Entry(win, textvariable=pages_var).grid(row=1, column=1, sticky=tk.W)
        ttk.Label(win, text='Text:').grid(row=2, column=0, sticky=tk.NW, padx=4, pady=4)
        text_box = ScrolledText(win, width=60, height=12)
        text_box.grid(row=2, column=1, padx=4, pady=4)
        if attachment:
            text_box.insert('1.0', attachment.text)

        def on_ok():
            title = title_var.get().strip()
            pages = pages_var.get().strip()
            text = text_box.get('1.0', 'end').strip()
            if not title:
                messagebox.showwarning('Validation', 'Title cannot be empty')
                return
            new = Attachment(title=title, pages=pages, text=text)
            if index is None:
                self.attachments.append(new)
                self.lb_attachments.insert('end', title)
            else:
                self.attachments[index] = new
                self.lb_attachments.delete(index)
                self.lb_attachments.insert(index, title)
            self._schedule_preview()
            win.destroy()

        btnf = ttk.Frame(win)
        btnf.grid(row=3, column=1, sticky=tk.E, pady=6)
        ttk.Button(btnf, text='OK', command=on_ok).pack(side=tk.LEFT, padx=4)
        ttk.Button(btnf, text='Cancel', command=win.destroy).pack(side=tk.LEFT)

    def _generate(self):
        subj = self.e_subject.get().strip()
        if not subj:
            messagebox.showwarning('Validation', 'Тема письма обязательна')
            return

        out_path = filedialog.asksaveasfilename(defaultextension='.docx', filetypes=[('Word', '*.docx')])
        if not out_path:
            return

        tpl = self.template_path
        if not tpl or not os.path.exists(tpl):
            if messagebox.askyesno('Template', 'Шаблон не выбран или не найден. Создать временный шаблон?'):
                tpl = os.path.join(tempfile.gettempdir(), 'lr_filp_sample_template.docx')
                create_sample_template(tpl)
            else:
                return

        doc = Document(tpl)
        mapping = {
            '{RECIPIENT_POST}': self.e_rec_post.get().strip(),
            '{RECIPIENT_NAME}': self.e_rec_name.get().strip(),
            '{LETTER_SUBJECT}': self.e_subject.get().strip(),
            '{DATE}': datetime.date.today().strftime('%d.%m.%Y'),
            '{LETTER_BODY}': self.t_body.get('1.0', 'end').strip(),
            '{SENDER_NAME}': self.e_snd_name.get().strip(),
            '{SIGNATURE}': self.e_signature.get().strip(),
        }

        # First replace placeholders
        replace_placeholders_doc(doc, mapping)

        # Insert attachments list and content
        insert_attachments_list(doc, self.attachments)
        insert_attachments_content(doc, self.attachments)

        doc.save(out_path)
        messagebox.showinfo('Saved', f'Document saved to: {out_path}')


def main():
    app = App()
    app.mainloop()


if __name__ == '__main__':
    main()
