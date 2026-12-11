import queue
import sys
import tkinter as tk
from pathlib import Path
from threading import Thread
from tkinter import filedialog, messagebox, ttk

from engine import Rule, WorksheetAdjustments
from rule_store import load_rules, save_rules
from updater import newer_release, open_installer
from version import VERSION


class App:
    def __init__(self, root):
        self.root = root
        self.rules = load_rules()
        self.book = None
        self.results = []
        self.update_events = queue.Queue()
        self.available_tag = None

        root.title(f'Ajustador Excel | {VERSION}')
        root.geometry('1080x560')
        root.minsize(760, 440)
        style = ttk.Style(root)
        style.theme_use('clam')
        style.configure('TButton', padding=(10, 5))
        style.configure('Treeview', rowheight=27)
        style.configure('Title.TLabel', font=('Segoe UI', 20, 'bold'))

        body = ttk.Frame(root, padding=20)
        body.pack(fill='both', expand=True)
        title = ttk.Frame(body)
        title.pack(fill='x')
        ttk.Label(title, text='Ajustador Excel', style='Title.TLabel').pack(side='left')
        self.update = ttk.Button(title, text='Buscar atualização', command=self.handle_update)
        if sys.platform == 'win32' and getattr(sys, 'frozen', False):
            self.update.pack(side='right')
            self.check_update()
            root.after(100, self.read_update_events)

        filebar = ttk.Frame(body)
        filebar.pack(fill='x', pady=(12, 8))
        ttk.Button(filebar, text='Abrir planilha', command=self.select_file).pack(side='left')
        self.filename = tk.StringVar(value='Selecione um arquivo .xlsx')
        ttk.Label(filebar, textvariable=self.filename).pack(side='left', padx=10)

        self.tabs = ttk.Notebook(body)
        self.tabs.pack(fill='both', expand=True)
        rules_tab = ttk.Frame(self.tabs, padding=10)
        self.preview_tab = ttk.Frame(self.tabs, padding=10)
        self.tabs.add(rules_tab, text='Regras')
        self.tabs.add(self.preview_tab, text='Prévia')
        actions = ttk.Frame(rules_tab)
        actions.pack(fill='x', pady=(0, 8))
        ttk.Button(actions, text='Nova regra', command=self.edit_rule).pack(side='left')
        ttk.Button(actions, text='Editar', command=lambda: self.edit_rule(edit=True)).pack(side='left', padx=6)
        ttk.Button(actions, text='Excluir', command=self.delete_rule).pack(side='left')
        self.rule_tree = self.table(rules_tab, [
            ('Operação relacionada', 144), ('Tipo da linha a excluir', 350),
            ('Tipo da linha que recebe o valor', 280)])
        self.rule_tree.bind('<Double-1>', lambda event: self.edit_rule(edit=True))

        self.preview_tree = self.table(self.preview_tab, [
            ('Operação', 115), ('Resultado', 205), ('Linha a excluir', 98),
            ('Somar', 84), ('Linha destino', 98), ('Antes', 84), ('Depois', 84)])
        bottom = ttk.Frame(body)
        bottom.pack(fill='x', pady=(12, 0))
        self.status = tk.StringVar(value='Abra uma planilha para conferir as regras cadastradas.')
        ttk.Label(bottom, textvariable=self.status, wraplength=480).pack(side='left', fill='x', expand=True)
        self.export_button = ttk.Button(bottom, text='Salvar cópia ajustada', command=self.export, state='disabled')
        self.export_button.pack(side='right')
        self.preview_button = ttk.Button(bottom, text='Conferir regras', command=self.preview, state='disabled')
        self.preview_button.pack(side='right', padx=6)
        self.refresh_rules()

    @staticmethod
    def table(parent, columns):
        box = ttk.Frame(parent)
        box.pack(fill='both', expand=True)
        box.columnconfigure(0, weight=1)
        box.rowconfigure(0, weight=1)
        tree = ttk.Treeview(box, columns=[name for name, _ in columns], show='headings', selectmode='browse')
        for name, width in columns:
            tree.heading(name, text=name)
            tree.column(name, width=width, minwidth=width, anchor='w')
        vertical = ttk.Scrollbar(box, orient='vertical', command=tree.yview)
        horizontal = ttk.Scrollbar(box, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        tree.grid(row=0, column=0, sticky='nsew')
        vertical.grid(row=0, column=1, sticky='ns')
        horizontal.grid(row=1, column=0, sticky='ew')
        return tree

    def refresh_rules(self):
        self.rule_tree.delete(*self.rule_tree.get_children())
        for index, rule in enumerate(self.rules):
            self.rule_tree.insert('', 'end', iid=str(index),
                                  values=(rule.operation, rule.source, rule.destination))

    def clear_preview(self, status):
        self.results = []
        self.preview_tree.delete(*self.preview_tree.get_children())
        self.export_button.configure(state='disabled')
        self.status.set(status)

    def commit_rules(self, new_rules):
        try:
            save_rules(new_rules)
        except OSError as error:
            messagebox.showerror('Falha ao salvar regras', str(error), parent=self.root)
            return False
        self.rules = new_rules
        self.refresh_rules()
        self.clear_preview('Regras salvas. Use Conferir regras para gerar a prévia.')
        return True

    def edit_rule(self, edit=False):
        selection = self.rule_tree.selection()
        if edit and not selection:
            return
        index = int(selection[0]) if edit else len(self.rules)
        current = self.rules[index] if edit else None
        dialog = tk.Toplevel(self.root)
        dialog.title('Editar regra' if edit else 'Nova regra')
        dialog.transient(self.root)
        dialog.grab_set()
        form = ttk.Frame(dialog, padding=18)
        form.pack(fill='both', expand=True)
        types = sorted(self.book.types.values(), key=str.casefold) if self.book else []
        fields = [
            ('Operação relacionada', '', current.operation if current else ''),
            ('Tipo da linha a excluir', types, current.source if current else ''),
            ('Tipo da linha que recebe o valor', types, current.destination if current else ''),
        ]
        entries = []
        for label, values, value in fields:
            ttk.Label(form, text=label).pack(anchor='w')
            entry = ttk.Combobox(form, values=values, width=59) if values else ttk.Entry(form, width=62)
            entry.insert(0, value)
            entry.pack(fill='x', pady=(3, 10))
            entries.append(entry)

        def submit(event=None):
            try:
                rule = Rule(*(entry.get() for entry in entries))
            except ValueError as error:
                messagebox.showwarning('Confira os campos', str(error), parent=dialog)
                return
            rules = self.rules.copy()
            rules[index:index + 1] = [rule]
            if self.commit_rules(rules):
                dialog.destroy()

        ttk.Button(form, text='Salvar regra', command=submit).pack(anchor='e')
        dialog.bind('<Return>', submit)
        dialog.bind('<Escape>', lambda event: dialog.destroy())
        entries[0].focus_set()

    def delete_rule(self):
        selection = self.rule_tree.selection()
        if selection and messagebox.askyesno('Excluir regra', 'Excluir a regra selecionada?', parent=self.root):
            rules = self.rules.copy()
            del rules[int(selection[0])]
            self.commit_rules(rules)

    def select_file(self):
        path = filedialog.askopenfilename(parent=self.root, filetypes=[('Planilhas Excel', '*.xlsx')])
        if not path:
            return
        try:
            book = WorksheetAdjustments(path)
        except Exception as error:
            messagebox.showerror('Falha ao abrir planilha', str(error), parent=self.root)
            return
        self.book = book
        self.filename.set(f'{self.book.path.name}  |  Aba {self.book.sheet.title}')
        self.preview_button.configure(state='normal')
        self.clear_preview('Planilha aberta. Use Conferir regras para gerar a prévia.')

    def preview(self):
        self.clear_preview('')
        self.results = self.book.preview(self.rules)
        ready = 0
        for result in self.results:
            values = (result.rule.operation, result.status)
            change = result.change
            if change:
                ready += 1
                values += (change.source_row, self.amount(change.source_value),
                           change.destination_row, self.amount(change.destination_value), self.amount(change.total))
            self.preview_tree.insert('', 'end', values=values)
        self.status.set(f'{ready} pronta(s) para aplicar · {len(self.results) - ready} sem alteração.')
        self.export_button.configure(state=('normal' if ready else 'disabled'))
        self.tabs.select(self.preview_tab)

    @staticmethod
    def amount(value):
        return format(value, '.2f').replace('.', ',')

    def export(self):
        path = filedialog.asksaveasfilename(
            parent=self.root, initialdir=self.book.path.parent,
            initialfile=self.book.path.stem + '_ajustado.xlsx',
            defaultextension='.xlsx', filetypes=[('Planilhas Excel', '*.xlsx')])
        if not path:
            return
        try:
            self.book.export(path, self.results)
        except Exception as error:
            messagebox.showerror('Falha ao salvar planilha', str(error), parent=self.root)
            return
        self.status.set(f'Cópia salva em {Path(path).name}.')
        messagebox.showinfo('Planilha ajustada', f'Cópia salva em\n{path}', parent=self.root)

    def run_update_task(self, name, action, background=False):
        def run():
            try:
                result = (name, action(), background)
            except Exception as error:
                result = ('error', str(error), background)
            self.update_events.put(result)
        Thread(target=run, daemon=True).start()

    def check_update(self, background=True):
        self.update.configure(state='disabled', text='Verificando…')
        self.run_update_task('check', newer_release, background)

    def handle_update(self):
        if not self.available_tag:
            self.check_update(background=False)
            return
        tag = self.available_tag
        if messagebox.askyesno('Atualização disponível',
                               f'Baixar e abrir o instalador da versão {tag}?', parent=self.root):
            self.update.configure(state='disabled', text='Baixando…')
            self.run_update_task('install', lambda: open_installer(tag))

    def read_update_events(self):
        try:
            action, value, background = self.update_events.get_nowait()
        except queue.Empty:
            self.root.after(100, self.read_update_events)
            return
        if action == 'install':
            self.root.destroy()
            return
        if action == 'check':
            self.available_tag = value
            if not value and not background:
                messagebox.showinfo('Atualizações', 'Nenhuma versão mais recente foi encontrada.', parent=self.root)
        if action == 'error' and not background:
            messagebox.showerror('Falha na atualização', value, parent=self.root)
        self.update.configure(state='normal',
                              text=f'Atualizar para {self.available_tag}' if self.available_tag else 'Buscar atualização')
        self.root.after(100, self.read_update_events)


if __name__ == '__main__':
    root = tk.Tk()
    try:
        App(root)
    except (OSError, ValueError, TypeError) as error:
        root.withdraw()
        messagebox.showerror('Falha ao abrir o Ajustador Excel', str(error), parent=root)
        root.destroy()
    else:
        root.mainloop()
