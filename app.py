import os
import tkinter as tk
from tkinter import filedialog, messagebox

from docx import Document


def create_sample_template(path: str = "template.docx"):
    """Create a small sample .docx template with placeholders."""
    doc = Document()
    doc.add_paragraph('Компания «Virtulum»')
    doc.add_paragraph('Кому: {RECIPIENT_POST}')
    doc.add_paragraph('{RECIPIENT_NAME}')
    doc.add_paragraph('Тема: {LETTER_SUBJECT}')
    doc.add_paragraph('')
    doc.add_paragraph('{LETTER_BODY}')

    # Add a small table with placeholders
    table = doc.add_table(rows=2, cols=2)
    table.cell(0, 0).text = 'Должность'
    table.cell(0, 1).text = '{RECIPIENT_POST}'
    table.cell(1, 0).text = 'ФИО'
    table.cell(1, 1).text = '{RECIPIENT_NAME}'

    # Header / footer placeholders
    section = doc.sections[0]
    header = section.header
    if header and header.paragraphs:
        header.paragraphs[0].text = 'Шапка: {RECIPIENT_NAME} — компания'
    footer = section.footer
    if footer and footer.paragraphs:
        footer.paragraphs[0].text = 'Подпись: {LETTER_SUBJECT} — конфиденциально'

    doc.save(path)


def _replace_placeholders_in_text(text: str, replacements: dict) -> str:
    new_text = text
    for key, val in replacements.items():
        placeholder = '{' + key + '}'
        new_text = new_text.replace(placeholder, val)
    return new_text


def _clear_paragraph_runs(paragraph):
    # Remove all runs from a paragraph (manipulates the underlying XML)
    for run in list(paragraph.runs):
        try:
            paragraph._p.remove(run._r)
        except Exception:
            # best-effort removal; ignore if it fails for some run
            pass


def replace_in_paragraph(paragraph, replacements: dict):
    text = ''.join(run.text for run in paragraph.runs)
    new_text = _replace_placeholders_in_text(text, replacements)
    if new_text != text:
        _clear_paragraph_runs(paragraph)
        paragraph.add_run(new_text)


def replace_in_table(table, replacements: dict):
    for row in table.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                replace_in_paragraph(paragraph, replacements)
            # nested tables
            for inner_table in cell.tables:
                replace_in_table(inner_table, replacements)


def replace_in_doc(doc: Document, replacements: dict):
    # Body paragraphs
    for paragraph in doc.paragraphs:
        replace_in_paragraph(paragraph, replacements)

    # Body tables
    for table in doc.tables:
        replace_in_table(table, replacements)

    # Headers and footers for each section
    for section in doc.sections:
        header = section.header
        if header:
            for paragraph in header.paragraphs:
                replace_in_paragraph(paragraph, replacements)
            for table in header.tables:
                replace_in_table(table, replacements)

        footer = section.footer
        if footer:
            for paragraph in footer.paragraphs:
                replace_in_paragraph(paragraph, replacements)
            for table in footer.tables:
                replace_in_table(table, replacements)


def generate_from_template(template_path: str, output_path: str, replacements: dict):
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template not found: {template_path}")
    doc = Document(template_path)
    replace_in_doc(doc, replacements)
    doc.save(output_path)


def build_gui():
    root = tk.Tk()
    root.title('Docx Template Replacer')

    frm = tk.Frame(root, padx=10, pady=10)
    frm.pack(fill=tk.BOTH, expand=True)

    # Template selection
    tk.Label(frm, text='Template (.docx):').grid(row=0, column=0, sticky='w')
    template_var = tk.StringVar(value=os.path.abspath('template.docx'))
    template_entry = tk.Entry(frm, textvariable=template_var, width=50)
    template_entry.grid(row=0, column=1, sticky='we')

    def browse_template():
        p = filedialog.askopenfilename(filetypes=[('Word files', '*.docx')])
        if p:
            template_var.set(p)

    tk.Button(frm, text='Browse', command=browse_template).grid(row=0, column=2, padx=5)

    # Recipient post
    tk.Label(frm, text='Должность адресата:').grid(row=1, column=0, sticky='w')
    post_var = tk.StringVar()
    tk.Entry(frm, textvariable=post_var, width=50).grid(row=1, column=1, columnspan=2, sticky='we')

    # Recipient name
    tk.Label(frm, text='ФИО адресата:').grid(row=2, column=0, sticky='w')
    name_var = tk.StringVar()
    tk.Entry(frm, textvariable=name_var, width=50).grid(row=2, column=1, columnspan=2, sticky='we')

    # Subject
    tk.Label(frm, text='Тема письма:').grid(row=3, column=0, sticky='w')
    subj_var = tk.StringVar()
    tk.Entry(frm, textvariable=subj_var, width=50).grid(row=3, column=1, columnspan=2, sticky='we')

    # Body text
    tk.Label(frm, text='Текст письма:').grid(row=4, column=0, sticky='nw')
    body_text = tk.Text(frm, width=60, height=12)
    body_text.grid(row=4, column=1, columnspan=2, sticky='we')

    # Output file
    tk.Label(frm, text='Output file:').grid(row=5, column=0, sticky='w')
    output_var = tk.StringVar(value=os.path.abspath('output.docx'))
    output_entry = tk.Entry(frm, textvariable=output_var, width=50)
    output_entry.grid(row=5, column=1, sticky='we')

    def browse_output():
        p = filedialog.asksaveasfilename(defaultextension='.docx', filetypes=[('Word files', '*.docx')])
        if p:
            output_var.set(p)

    tk.Button(frm, text='Browse', command=browse_output).grid(row=5, column=2, padx=5)

    # Actions
    def on_create_sample():
        path = filedialog.asksaveasfilename(defaultextension='.docx', initialfile='template.docx', filetypes=[('Word files', '*.docx')])
        if not path:
            return
        try:
            create_sample_template(path)
            messagebox.showinfo('Готово', f'Шаблон сохранён: {path}')
            template_var.set(path)
        except Exception as e:
            messagebox.showerror('Ошибка', str(e))

    def on_generate():
        tpl = template_var.get().strip()
        outp = output_var.get().strip()
        if not tpl or not os.path.exists(tpl):
            messagebox.showerror('Ошибка', 'Укажите корректный шаблон .docx')
            return
        if not outp:
            messagebox.showerror('Ошибка', 'Укажите имя выходного файла')
            return

        replacements = {
            'RECIPIENT_POST': post_var.get().strip(),
            'RECIPIENT_NAME': name_var.get().strip(),
            'LETTER_SUBJECT': subj_var.get().strip(),
            'LETTER_BODY': body_text.get('1.0', tk.END).rstrip(),
        }

        try:
            generate_from_template(tpl, outp, replacements)
            messagebox.showinfo('Готово', f'Документ создан: {outp}')
            # try to open the file (Windows)
            try:
                if os.name == 'nt':
                    os.startfile(outp)
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror('Ошибка', str(e))

    btn_frame = tk.Frame(frm)
    btn_frame.grid(row=6, column=0, columnspan=3, pady=(10, 0))
    tk.Button(btn_frame, text='Create sample template', command=on_create_sample).pack(side=tk.LEFT, padx=5)
    tk.Button(btn_frame, text='Generate document', command=on_generate).pack(side=tk.LEFT, padx=5)

    # Layout stretching
    frm.columnconfigure(1, weight=1)

    root.mainloop()


if __name__ == '__main__':
    build_gui()
