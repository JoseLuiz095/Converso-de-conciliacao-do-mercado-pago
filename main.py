Attempting to perform the InitializeDefaultDrives operation on the 'FileSystem' provider failed.
import queue
import sys
import tkinter as tk
from pathlib import Path
from threading import Thread
from tkinter import filedialog, messagebox, ttk

from engine import Rule, WorksheetAdjustments, normalize
from rule_store import load_rules, save_rules
from updater import newer_release, open_installer
from version import VERSION


PAGE = '#edf2f6'
SURFACE = '#ffffff'
INK = '#182b3d'
MUTED = '#42586c'
LINE = '#d7e1e9'
NAVY = '#132c42'
TEAL = '#0d655b'
GREEN = '#e7f4ef'
RED = '#8b3044'
ROSE = '#f9edf0'
AMBER = '#785009'
YELLOW = '#fff4da'
FONT = 'Segoe UI' if sys.platform == 'win32' else 'DejaVu Sans'
INSTALLED = sys.platform == 'win32' and (
    '--installed' in sys.argv or getattr(sys, 'frozen', False)
)


def label(parent, text='', *, size=10, bold=False, fg=INK, bg=SURFACE, **options):
    return tk.Label(parent, text=text, fg=fg, bg=bg, anchor='w', justify='left',
                    font=(FONT, size, 'bold' if bold else 'normal'), **options)


def panel(parent, bg=SURFACE):
    return tk.Frame(parent, bg=bg, highlightthickness=1, highlightbackground=LINE)


def amount(value):
    formatted = format(abs(value), ',.2f').translate(str.maketrans(',.', '.,'))
    sign = '-' if value < 0 else ''
    return f'{sign}R$ {formatted}'


def configure_styles(root):
    style = ttk.Style(root)
    style.theme_use('clam')
    style.configure('TButton', padding=(11, 6), font=(FONT, 10), background=SURFACE,
                    foreground=INK, bordercolor=LINE, lightcolor=SURFACE, darkcolor=SURFACE)
    style.map('TButton', background=[('pressed', LINE), ('active', PAGE)])
    style.configure('Primary.TButton', background=TEAL, foreground=SURFACE,
                    bordercolor=TEAL, lightcolor=TEAL, darkcolor=TEAL, font=(FONT, 10, 'bold'))
    style.map('Primary.TButton',
              background=[('disabled', '#e1e9ee'), ('pressed', '#08443d'), ('active', '#10796e')],
              foreground=[('disabled', MUTED)])
    style.configure('Treeview', rowheight=31, foreground=INK, background=SURFACE,
                    fieldbackground=SURFACE, borderwidth=0, relief='flat', font=(FONT, 10))
    style.configure('Treeview.Heading', background=PAGE, borderwidth=0, relief='flat',
                    foreground=MUTED, font=(FONT, 9, 'bold'))
    style.configure('Vertical.TScrollbar', background=LINE, troughcolor=PAGE, bordercolor=PAGE,
                    lightcolor=LINE, darkcolor=LINE, arrowsize=10)
    style.map('Treeview', background=[('selected', '#d7ebe8')], foreground=[('selected', INK)])
    style.configure('TEntry', padding=(7, 5), fieldbackground=SURFACE)
    style.configure('TCombobox', padding=(7, 5), fieldbackground=SURFACE)


class App:
    def __init__(self, root):
        self.root = root
        self.rules = load_rules()
        self.book = None
        self.results = []
        self.update_events = queue.Queue()
        self.available_tag = None

        root.title(f'Ajustador Excel | {VERSION}')
        root.geometry('1020x610')
        root.minsize(840, 550)
        root.configure(bg=PAGE)
        root.option_add('*TCombobox*Listbox.font', (FONT, 10))
        configure_styles(root)

        self.build_header()
        self.build_footer()
        body = tk.Frame(root, bg=PAGE, padx=20, pady=14)
        body.pack(fill='both', expand=True)
        self.build_file_bar(body)

        workspace = tk.Frame(body, bg=PAGE)
        workspace.pack(fill='both', expand=True, pady=(12, 0))
        self.build_sidebar(workspace)
        self.build_detail(workspace)
        self.refresh_rules()

    def build_header(self):
        header = tk.Frame(self.root, bg=NAVY, padx=22, pady=12)
        header.pack(fill='x')
        label(header, 'Ajustador Excel', size=21, bold=True, fg=SURFACE, bg=NAVY).pack(side='left')
        label(header, f'v{VERSION}', size=9, fg='#c9dae7', bg=NAVY).pack(side='left', padx=(12, 0))
        self.update = ttk.Button(header, text='Buscar atualiza��o', command=self.handle_update)
        if INSTALLED:
            self.update.pack(side='right')
            self.check_update()
            self.root.after(100, self.read_update_events)

    def build_file_bar(self, parent):
        card = panel(parent)
        card.pack(side='top', fill='x')
        action = ttk.Button(card, text='Abrir planilha', style='Primary.TButton', command=self.select_file)
        action.pack(side='right', padx=14, pady=10)
        self.file_title = tk.StringVar(value='Selecione a planilha de origem')
        self.file_info = tk.StringVar(value='Arquivo Excel (.xlsx)')
        info = tk.Frame(card, bg=SURFACE)
        info.pack(side='left', fill='x', expand=True, padx=14, pady=8)
        title = label(info, textvariable=self.file_title, size=11, bold=True)
        title.pack(fill='x')
        label(info, textvariable=self.file_info, fg=MUTED, size=9).pack(fill='x', pady=(1, 0))
        card.bind('<Configure>', lambda event: title.configure(wraplength=max(180, event.width - 200)))

    def build_sidebar(self, parent):
        sidebar = panel(parent)
        sidebar.pack(side='left', fill='y', padx=(0, 12))
        heading = tk.Frame(sidebar, bg=SURFACE, padx=12, pady=10)
        heading.pack(fill='x')
        label(heading, 'Regras', size=13, bold=True).pack(side='left')
        ttk.Button(heading, text='Nova regra', command=self.edit_rule).pack(side='right')
        actions = tk.Frame(sidebar, bg=SURFACE, padx=10, pady=10)
        actions.pack(side='bottom', fill='x')
        self.edit_button = ttk.Button(actions, text='Editar', command=self.edit_selected)
        self.edit_button.pack(side='left', fill='x', expand=True, padx=(0, 4))
        self.delete_button = ttk.Button(actions, text='Excluir', command=self.delete_rule)
        self.delete_button.pack(side='left', fill='x', expand=True, padx=(4, 0))
        columns = ('operation', 'status')
        listing = tk.Frame(sidebar, bg=SURFACE)
        listing.pack(fill='both', expand=True, padx=8)
        self.rule_list = ttk.Treeview(listing, columns=columns, show='headings', selectmode='browse', height=6)
        self.rule_list.heading('operation', text='Remover tipo')
        self.rule_list.heading('status', text='Situa��o')
        self.rule_list.column('operation', width=190, minwidth=110, stretch=False, anchor='w')
        self.rule_list.column('status', width=83, minwidth=78, stretch=False, anchor='w')
        scrollbar = ttk.Scrollbar(listing, orient='vertical', command=self.rule_list.yview)
        scrollbar.pack(side='right', fill='y')
        self.rule_list.configure(yscrollcommand=scrollbar.set)
        self.rule_list.pack(fill='both', expand=True)
        self.rule_list.tag_configure('ready', foreground=TEAL)
        self.rule_list.tag_configure('skipped', foreground=AMBER)
        self.rule_list.bind('<<TreeviewSelect>>', self.show_rule)
        self.rule_list.bind('<Double-1>', self.open_rule_from_list)
        self.rule_list.bind('<Return>', self.open_rule_from_list)

    def build_detail(self, parent):
        self.detail = panel(parent)
        self.detail.pack(side='left', fill='both', expand=True)
        self.detail_content = tk.Frame(self.detail, bg=SURFACE, padx=18, pady=15)
        self.detail_content.pack(fill='both', expand=True)
        self.detail_content.columnconfigure((0, 1), weight=1, uniform='rule')

    def build_footer(self):
        footer = tk.Frame(self.root, bg=SURFACE, padx=20, pady=10, highlightthickness=1,
                          highlightbackground=LINE)
        footer.pack(side='bottom', fill='x')
        self.export_button = ttk.Button(footer, text='Salvar c�pia ajustada', style='Primary.TButton',
                                        command=self.export)
        self.export_button.pack(side='right')
        self.status = tk.StringVar()
        status = label(footer, textvariable=self.status, fg=MUTED)
        status.pack(side='left', fill='x', expand=True, padx=(0, 12))
        footer.bind('<Configure>', lambda event: status.configure(wraplength=max(180, event.width - 270)))

    def selected_index(self):
        selection = self.rule_list.selection()
        return int(selection[0]) if selection else None

    def refresh_rules(self, select=0):
        self.results = self.book.preview(self.rules) if self.book else []
        self.rule_list.delete(*self.rule_list.get_children())
        for index, rule in enumerate(self.rules):
            matches = [r for r in self.results if r.rule_index == index]
            ready_count = sum(r.change is not None for r in matches)
            if ready_count:
                status, tag = f'{ready_count} pronta(s)', 'ready'
            elif matches:
                status, tag = 'Ignorada', 'skipped'
            else:
                status, tag = 'A conferir', ''
            self.rule_list.insert('', 'end', iid=str(index), values=(rule.source, status), tags=(tag,))
        if self.rules:
            item = str(min(select, len(self.rules) - 1))
            self.rule_list.selection_set(item)
            self.rule_list.focus(item)
            self.rule_list.see(item)
        ready = sum(result.change is not None for result in self.results)
        if not self.rules:
            status = 'Cadastre uma regra para ajustar a planilha.'
        elif not self.book:
            status = 'Abra uma planilha para conferir os valores de todas as regras.'
        else:
            ignored = len(self.results) - ready
            if ready == 1:
                apply_text = '1 ajuste ser� aplicado'
            elif ready:
                apply_text = f'{ready} ajustes ser�o aplicados'
            else:
                apply_text = 'Nenhum ajuste ser� aplicado'
            skip_text = f'{ignored} sem ajuste'
            status = f'{apply_text}  �  {skip_text}' if ignored else apply_text
        self.status.set(status)
        self.export_button.configure(state='normal' if ready else 'disabled')
        self.show_rule()

    def show_rule(self, event=None, match_index=0):
        index = self.selected_index()
        has_selection = index is not None
        for button in (self.edit_button, self.delete_button):
            button.configure(state='normal' if has_selection else 'disabled')
        frame = self.detail_content
        for widget in frame.winfo_children():
            widget.destroy()
        if index is None:
            label(frame, 'Nenhuma regra cadastrada', size=17, bold=True).grid(
                row=0, columnspan=2, sticky='w', pady=(0, 6))
            label(frame, 'Use Nova regra para definir quais linhas deseja consolidar.', fg=MUTED,
                  wraplength=380).grid(row=1, columnspan=2, sticky='w')
            return

        rule = self.rules[index]
        matches = [r for r in self.results if r.rule_index == index]
        result = matches[match_index] if matches else None
        change = result.change if result else None
        label(frame, 'Todas as opera��es relacionadas', size=17, bold=True).grid(
            row=0, columnspan=2, sticky='w')
        label(frame, 'A origem sai da c�pia. O valor dela � somado ao destino.',
              fg=MUTED, wraplength=480).grid(row=1, columnspan=2, sticky='w', pady=(2, 10))

        if matches:
            ready = sum(r.change is not None for r in matches)
            choices = [f'{r.operation or "Sem correspond�ncia"} - {r.status}' for r in matches]
            label(frame, f'{ready} ajuste(s) pronto(s) de {len(matches)} ocorr�ncia(s)', fg=MUTED).grid(
                row=4, columnspan=2, sticky='w', pady=(10, 2))
            selector = ttk.Combobox(frame, values=choices, state='readonly')
            selector.current(match_index)
            selector.grid(row=5, columnspan=2, sticky='ew')
            selector.bind('<<ComboboxSelected>>', lambda event: self.show_rule(match_index=selector.current()))
        source = change.source_row if change else None
        destination = change.destination_row if change else None
        self.rule_card(frame, 0, 'Remover esta linha', rule.source, source, RED, ROSE)
        self.rule_card(frame, 1, 'Somar o valor nesta linha', rule.destination, destination, TEAL, GREEN)

        if change:
            self.show_calculation(frame, change)
        else:
            text = self.explain_skip(result) if result else 'Abra uma planilha para ver a soma desta regra.'
            color, background = (AMBER, YELLOW) if result else (MUTED, PAGE)
            notice = label(frame, text, fg=color, bg=background, padx=10, pady=7, wraplength=400)
            notice.grid(row=3, columnspan=2, sticky='ew', pady=(13, 0))

    def explain_skip(self, result):
        reasons = {
            'Origem e destino ausentes': 'Os dois tipos de linha est�o ausentes nesta opera��o.',
            'Linha de origem ausente': 'A linha que seria removida est� ausente.',
            'Linha de destino ausente': 'A linha que receberia o valor est� ausente.',
            'Mais de uma origem ou destino': 'H� linhas repetidas para um dos tipos escolhidos.',
            'Conflito entre regras': 'Outra regra usa uma das mesmas linhas.',
        }
        return reasons.get(result.status, result.status)

    @staticmethod
    def rule_card(parent, column, caption, kind, row, foreground, background):
        card = tk.Frame(parent, bg=background, padx=12, pady=12)
        card.grid(row=2, column=column, sticky='nsew', padx=(0, 5) if column == 0 else (5, 0))
        label(card, caption, fg=foreground, bg=background, bold=True).pack(fill='x')
        name = label(card, kind, bg=background, size=11, bold=True, wraplength=190)
        name.pack(fill='x', pady=(3, 3))
        card.bind('<Configure>', lambda event: name.configure(wraplength=max(120, event.width - 26)))
        if row is not None:
            label(card, f'Linha {row} no Excel', fg=MUTED, bg=background, size=9).pack(fill='x')

    @staticmethod
    def show_calculation(parent, change):
        totals = tk.Frame(parent, bg=SURFACE)
        totals.grid(row=3, columnspan=2, sticky='ew', pady=(13, 0))
        totals.columnconfigure((0, 2, 4), weight=1, uniform='value')
        values = (
            ('Destino antes', change.destination_value, INK, PAGE),
            ('Valor da linha removida', change.source_value, RED, ROSE),
            ('Destino depois', change.total, TEAL, GREEN),
        )
        for i, (title, value, foreground, background) in enumerate(values):
            tile = tk.Frame(totals, bg=background, padx=10, pady=10)
            tile.grid(row=0, column=i * 2, sticky='nsew')
            caption = label(tile, title, fg=MUTED, bg=background, size=9, wraplength=111)
            caption.pack(fill='x')
            tile.bind('<Configure>', lambda event, item=caption: item.configure(
                wraplength=max(90, event.width - 18)))
            display_value = amount(value)
            size = 14 if len(display_value) <= 16 else 10
            label(tile, display_value, fg=foreground, bg=background, size=size, bold=True).pack(
                side='bottom', fill='x', pady=(3, 0))
        label(totals, '+', size=13, bold=True, padx=4).grid(row=0, column=1)
        label(totals, '=', size=13, bold=True, padx=4).grid(row=0, column=3)

    def commit_rules(self, new_rules, select):
        try:
            save_rules(new_rules)
        except OSError as error:
            messagebox.showerror('Falha ao salvar regras', str(error), parent=self.root)
            return False
        self.rules = new_rules
        self.refresh_rules(select=select)
        return True

    def open_rule_from_list(self, event):
        if event.type == tk.EventType.ButtonPress:
            item = self.rule_list.identify_row(event.y)
            if not item:
                return
            self.rule_list.selection_set(item)
        self.edit_selected()

    def edit_selected(self):
        index = self.selected_index()
        if index is not None:
            self.edit_rule(index)

    def edit_rule(self, index=None):
        current = self.rules[index] if index is not None else None
        dialog = tk.Toplevel(self.root)
        title = 'Editar regra' if current else 'Nova regra'
        dialog.title(title)
        dialog.transient(self.root)
        dialog.configure(bg=SURFACE)
        dialog.minsize(490, 360)
        form = tk.Frame(dialog, bg=SURFACE, padx=20, pady=14)
        form.pack(fill='both', expand=True)
        label(form, title, size=18, bold=True).pack(fill='x')

        source = tk.StringVar(value=current.source if current else '')
        destination = tk.StringVar(value=current.destination if current else '')
        label(form, 'Opera��o relacionada: correspond�ncia autom�tica', fg=MUTED,
              wraplength=440).pack(fill='x', pady=(8, 2))
        options = sorted(self.book.types.values(), key=str.casefold) if self.book else []
        source_box = self.rule_input(form, 'Remover a linha deste tipo', source, fg=RED, values=options)
        target_box = self.rule_input(form, 'Somar o valor � linha deste tipo', destination, fg=TEAL, values=options)

        message = tk.StringVar()
        feedback = label(form, textvariable=message, bg=PAGE, fg=MUTED, padx=8, pady=7,
                         wraplength=440)
        feedback.pack(fill='x', pady=(10, 10))

        def update_fields(*_):
            if not (source.get().strip() and destination.get().strip()):
                message.set('Escolha os dois tipos. O v�nculo usa o mesmo c�digo automaticamente.')
                return
            try:
                rule = Rule(source.get(), destination.get())
            except ValueError as error:
                message.set(str(error))
                return
            if not self.book:
                message.set('A regra ser� conferida em todas as opera��es ao abrir uma planilha.')
                return
            rules = candidate_rules(rule)
            matches = [r for r in self.book.preview(rules) if r.rule_index == rule_index]
            ready = sum(r.change is not None for r in matches)
            message.set(f'Na planilha aberta: {ready} ajuste(s) pronto(s); {len(matches) - ready} sem ajuste.')

        def candidate_rules(rule):
            rules = self.rules.copy()
            rules[rule_index:rule_index + 1] = [rule]
            return rules

        def submit(event=None):
            try:
                rule = Rule(source.get(), destination.get())
            except ValueError as error:
                messagebox.showwarning('Confira os campos', str(error), parent=dialog)
                return
            key = (normalize(rule.source), normalize(rule.destination))
            if any((normalize(other.source), normalize(other.destination)) == key
                   for i, other in enumerate(self.rules) if i != rule_index):
                messagebox.showwarning('Confira os campos', 'J� existe uma regra com esses tipos.', parent=dialog)
                return
            if self.commit_rules(candidate_rules(rule), rule_index):
                dialog.destroy()

        rule_index = len(self.rules) if index is None else index
        for field in (source, destination):
            field.trace_add('write', update_fields)
        update_fields()
        buttons = tk.Frame(form, bg=SURFACE)
        buttons.pack(fill='x')
        ttk.Button(buttons, text='Salvar regra', style='Primary.TButton', command=submit).pack(side='right')
        ttk.Button(buttons, text='Cancelar', command=dialog.destroy).pack(side='right', padx=(0, 7))
        dialog.bind('<Escape>', lambda event: dialog.destroy())
        dialog.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - dialog.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - dialog.winfo_reqheight()) // 2
        dialog.geometry(f'+{max(x, 0)}+{max(y, 0)}')
        dialog.grab_set()
        source_box.focus_set()
        return dialog

    @staticmethod
    def rule_input(parent, title, variable, fg=INK, values=()):
        label(parent, title, fg=fg, bold=True).pack(fill='x', pady=(9, 2))
        field = ttk.Combobox(parent, textvariable=variable, values=values, font=(FONT, 10))
        field.pack(fill='x')
        return field

    def delete_rule(self):
        index = self.selected_index()
        if index is None:
            return
        rule = self.rules[index]
        question = f'Excluir o ajuste "{rule.source}" em todas as opera��es?'
        if messagebox.askyesno('Excluir regra', question, parent=self.root):
            rules = self.rules.copy()
            del rules[index]
            self.commit_rules(rules, index)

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
        self.file_title.set(book.path.name)
        self.file_info.set(f'Aba {book.sheet.title}  �  Pr�via calculada')
        self.refresh_rules(select=self.selected_index() or 0)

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
        self.status.set(f'C�pia salva em {Path(path).name}.')
        messagebox.showinfo('Planilha ajustada', f'C�pia salva em\n{path}', parent=self.root)

    def run_update_task(self, name, action, background=False):
        def run():
            try:
                result = (name, action(), background)
            except Exception as error:
                result = ('error', str(error), background)
            self.update_events.put(result)
        Thread(target=run, daemon=True).start()

    def check_update(self, background=True):
        self.update.configure(state='disabled', text='Verificando.')
        self.run_update_task('check', newer_release, background)

    def handle_update(self):
        if not self.available_tag:
            self.check_update(background=False)
            return
        tag = self.available_tag
        if messagebox.askyesno('Atualiza��o dispon�vel',
                               f'Baixar e abrir o instalador da vers�o {tag}?', parent=self.root):
            self.update.configure(state='disabled', text='Baixando.')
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
                messagebox.showinfo('Atualiza��es', 'Nenhuma vers�o mais recente foi encontrada.', parent=self.root)
        if action == 'error' and not background:
            messagebox.showerror('Falha na atualiza��o', value, parent=self.root)
        self.update.configure(state='normal',
                              text=f'Atualizar para {self.available_tag}' if self.available_tag else 'Buscar atualiza��o')
        self.root.after(100, self.read_update_events)


def mark_app_open():
    from ctypes import WinDLL, WinError, get_last_error, wintypes

    kernel = WinDLL('kernel32', use_last_error=True)
    create_mutex = kernel.CreateMutexW
    create_mutex.argtypes = (wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR)
    create_mutex.restype = wintypes.HANDLE
    if not create_mutex(None, False, r'Local\AjustadorExcel.WorkbookEditor'):
        raise WinError(get_last_error())
    # O Windows fecha o handle ao encerrar o processo.


if __name__ == '__main__':
    root = tk.Tk()
    try:
        if INSTALLED:
            mark_app_open()
            icon = Path(__file__).resolve().parent.parent / 'AjustadorExcel.ico'
            if icon.is_file():
                root.iconbitmap(default=str(icon))
        App(root)
    except (OSError, ValueError, TypeError) as error:
        root.withdraw()
        messagebox.showerror('Falha ao abrir o Ajustador Excel', str(error), parent=root)
        root.destroy()
    else:
        root.mainloop()

