# -*- coding: utf-8 -*-
"""
Настольный интерфейс Офисного поисковика (tkinter).
Использует ту же file_index.db — переиндексация не нужна.
"""
from __future__ import print_function

import os
import sys
import threading
import time

try:
    import tkinter as tk
    from tkinter import ttk, messagebox, filedialog
except Exception as e:
    raise SystemExit('tkinter недоступен: %s' % e)

import office_search_server as core

# На случай запуска без предварительной регистрации модуля
if not hasattr(core, 'run_search'):
    core = sys.modules.get('__main__', core)


SORT_OPTIONS = [
    ('rank', 'по релевантности'),
    ('mtime', 'сначала новые'),
    ('mtime_asc', 'сначала старые'),
    ('size', 'сначала большие'),
    ('size_asc', 'сначала маленькие'),
    ('name', 'по имени'),
]


class OfficeSearchApp(object):
    def __init__(self, start_hidden=False):
        self.root = tk.Tk()
        self.root.title('Офисный поисковик v%s' % core.VERSION)
        self.root.geometry('980x640')
        self.root.minsize(720, 480)

        self.results = []
        self.suggest_items = []
        self.suggest_index = -1
        self._search_after = None
        self._suggest_after = None
        self._status_after = None
        self._closing = False
        self._tray = None
        self.start_hidden = start_hidden

        self._set_icon()
        self._build_ui()
        self._bind_keys()

        self.root.protocol('WM_DELETE_WINDOW', self.hide_to_tray)
        self.root.after(400, self.refresh_status)
        self.root.after(600, self._poll_show_signal)

        if start_hidden:
            self.root.withdraw()
        else:
            self.root.after(200, lambda: self.query_entry.focus_set())

    def _set_icon(self):
        candidates = []
        meipass = getattr(sys, '_MEIPASS', None)
        if meipass:
            candidates.append(os.path.join(meipass, 'icon.ico'))
        candidates.append(os.path.join(core.BASE_DIR, 'icon.ico'))
        if core.IS_FROZEN:
            candidates.append(sys.executable)
        for path in candidates:
            if path and os.path.exists(path):
                try:
                    self.root.iconbitmap(path)
                    return
                except Exception:
                    continue

    def _build_ui(self):
        self.root.columnconfigure(0, weight=1)
        self.root.rowconfigure(1, weight=1)

        top = ttk.Frame(self.root, padding=(12, 10, 12, 6))
        top.grid(row=0, column=0, sticky='ew')
        top.columnconfigure(0, weight=1)

        title = ttk.Label(top, text='Офисный поисковик', font=('Segoe UI', 16, 'bold'))
        title.grid(row=0, column=0, sticky='w')
        btns = ttk.Frame(top)
        btns.grid(row=0, column=1, sticky='e')
        ttk.Button(btns, text='Справка', command=self.show_help).pack(side='left', padx=3)
        ttk.Button(btns, text='Настройки', command=self.open_settings).pack(side='left', padx=3)

        search_row = ttk.Frame(top)
        search_row.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(10, 0))
        search_row.columnconfigure(0, weight=1)

        self.query_var = tk.StringVar()
        self.query_entry = ttk.Entry(search_row, textvariable=self.query_var, font=('Segoe UI', 12))
        self.query_entry.grid(row=0, column=0, sticky='ew', padx=(0, 8))
        ttk.Button(search_row, text='Найти', command=self.do_search).grid(row=0, column=1)

        opts = ttk.Frame(top)
        opts.grid(row=2, column=0, columnspan=2, sticky='ew', pady=(8, 0))
        ttk.Label(opts, text='Сортировка:').pack(side='left')
        self.sort_var = tk.StringVar(value='rank')
        self.sort_combo = ttk.Combobox(
            opts, textvariable=self.sort_var, state='readonly', width=22,
            values=[x[1] for x in SORT_OPTIONS]
        )
        self.sort_combo.current(0)
        self.sort_combo.pack(side='left', padx=(6, 16))
        self.sort_combo.bind('<<ComboboxSelected>>', lambda e: self.do_search())

        self.stats_var = tk.StringVar(value='Введите запрос (от 2 символов)')
        ttk.Label(opts, textvariable=self.stats_var).pack(side='left')

        # Suggest popup
        self.suggest_win = None

        mid = ttk.Panedwindow(self.root, orient='vertical')
        mid.grid(row=1, column=0, sticky='nsew', padx=12, pady=(0, 6))

        list_frame = ttk.Frame(mid)
        detail_frame = ttk.Frame(mid)
        mid.add(list_frame, weight=3)
        mid.add(detail_frame, weight=2)

        list_frame.columnconfigure(0, weight=1)
        list_frame.rowconfigure(0, weight=1)

        cols = ('filename', 'ext', 'size', 'mtime', 'author')
        self.tree = ttk.Treeview(list_frame, columns=cols, show='headings', selectmode='browse')
        self.tree.heading('filename', text='Имя файла')
        self.tree.heading('ext', text='Тип')
        self.tree.heading('size', text='Размер')
        self.tree.heading('mtime', text='Изменён')
        self.tree.heading('author', text='Автор')
        self.tree.column('filename', width=360, minwidth=140)
        self.tree.column('ext', width=60, minwidth=40, stretch=False)
        self.tree.column('size', width=90, minwidth=60, stretch=False)
        self.tree.column('mtime', width=130, minwidth=90, stretch=False)
        self.tree.column('author', width=140, minwidth=60)
        scroll = ttk.Scrollbar(list_frame, orient='vertical', command=self.tree.yview)
        self.tree.configure(yscrollcommand=scroll.set)
        self.tree.grid(row=0, column=0, sticky='nsew')
        scroll.grid(row=0, column=1, sticky='ns')
        self.tree.bind('<<TreeviewSelect>>', self.on_select)
        self.tree.bind('<Double-1>', lambda e: self.open_selected())
        self.tree.bind('<Return>', lambda e: self.open_selected())

        act = ttk.Frame(list_frame)
        act.grid(row=1, column=0, columnspan=2, sticky='ew', pady=(6, 0))
        ttk.Button(act, text='Открыть файл', command=self.open_selected).pack(side='left', padx=(0, 6))
        ttk.Button(act, text='В проводнике', command=self.reveal_selected).pack(side='left', padx=(0, 6))
        ttk.Button(act, text='Копировать путь', command=self.copy_selected).pack(side='left')

        detail_frame.columnconfigure(0, weight=1)
        detail_frame.rowconfigure(1, weight=1)
        ttk.Label(detail_frame, text='Фрагмент:').grid(row=0, column=0, sticky='w')
        self.snippet = tk.Text(detail_frame, height=8, wrap='word', font=('Segoe UI', 10), relief='solid', borderwidth=1)
        self.snippet.grid(row=1, column=0, sticky='nsew')
        self.snippet.configure(state='disabled')
        self.path_var = tk.StringVar()
        ttk.Label(detail_frame, textvariable=self.path_var, wraplength=900).grid(row=2, column=0, sticky='ew', pady=(4, 0))

        bottom = ttk.Frame(self.root, padding=(12, 0, 12, 10))
        bottom.grid(row=2, column=0, sticky='ew')
        bottom.columnconfigure(0, weight=1)
        self.status_var = tk.StringVar(value='Готово')
        ttk.Label(bottom, textvariable=self.status_var).grid(row=0, column=0, sticky='w')
        ttk.Label(bottom, text='Закрытие окна — в трей · Выход — ПКМ по иконке').grid(row=0, column=1, sticky='e')

        self.query_var.trace_add('write', self._on_query_change)

    def _bind_keys(self):
        self.query_entry.bind('<Return>', self._on_query_enter)
        self.query_entry.bind('<Down>', self._suggest_down)
        self.query_entry.bind('<Up>', self._suggest_up)
        self.query_entry.bind('<Escape>', lambda e: self._hide_suggest())

    def current_sort_key(self):
        label = self.sort_combo.get()
        for key, name in SORT_OPTIONS:
            if name == label:
                return key
        return 'rank'

    def _on_query_change(self, *_args):
        if self._search_after:
            self.root.after_cancel(self._search_after)
        if self._suggest_after:
            self.root.after_cancel(self._suggest_after)
        self._suggest_after = self.root.after(180, self.load_suggest)
        self._search_after = self.root.after(450, self.do_search)

    def _on_query_enter(self, event):
        if self.suggest_index >= 0 and self.suggest_items:
            self._apply_suggest(self.suggest_index)
            return 'break'
        self._hide_suggest()
        self.do_search()
        return 'break'

    def load_suggest(self):
        q = self.query_var.get().strip()
        if len(q) < 2:
            self._hide_suggest()
            return
        items = core.get_suggestions_list(q)
        self._show_suggest(items)

    def _show_suggest(self, items):
        self.suggest_items = items or []
        self.suggest_index = -1
        if not self.suggest_items:
            self._hide_suggest()
            return
        if self.suggest_win is None or not self.suggest_win.winfo_exists():
            self.suggest_win = tk.Toplevel(self.root)
            self.suggest_win.overrideredirect(True)
            self.suggest_win.attributes('-topmost', True)
            self.suggest_list = tk.Listbox(self.suggest_win, font=('Segoe UI', 10), activestyle='dotbox')
            self.suggest_list.pack(fill='both', expand=True)
            self.suggest_list.bind('<ButtonRelease-1>', self._suggest_click)
        self.suggest_list.delete(0, 'end')
        for it in self.suggest_items:
            self.suggest_list.insert('end', it)
        try:
            x = self.query_entry.winfo_rootx()
            y = self.query_entry.winfo_rooty() + self.query_entry.winfo_height()
            w = self.query_entry.winfo_width()
            h = min(220, 22 * len(self.suggest_items) + 4)
            self.suggest_win.geometry('%dx%d+%d+%d' % (w, h, x, y))
            self.suggest_win.deiconify()
        except Exception:
            pass

    def _hide_suggest(self):
        self.suggest_items = []
        self.suggest_index = -1
        if self.suggest_win is not None and self.suggest_win.winfo_exists():
            self.suggest_win.withdraw()

    def _suggest_click(self, _event=None):
        sel = self.suggest_list.curselection()
        if sel:
            self._apply_suggest(sel[0])

    def _suggest_down(self, _event=None):
        if not self.suggest_items:
            return
        if self.suggest_index < 0:
            self.suggest_index = 0
        else:
            self.suggest_index = (self.suggest_index + 1) % len(self.suggest_items)
        self.suggest_list.selection_clear(0, 'end')
        self.suggest_list.selection_set(self.suggest_index)
        self.suggest_list.activate(self.suggest_index)
        return 'break'

    def _suggest_up(self, _event=None):
        if not self.suggest_items:
            return
        if self.suggest_index < 0:
            self.suggest_index = len(self.suggest_items) - 1
        else:
            self.suggest_index = (self.suggest_index - 1) % len(self.suggest_items)
        self.suggest_list.selection_clear(0, 'end')
        self.suggest_list.selection_set(self.suggest_index)
        self.suggest_list.activate(self.suggest_index)
        return 'break'

    def _apply_suggest(self, idx):
        if idx < 0 or idx >= len(self.suggest_items):
            return
        parts = self.query_var.get().split()
        if not parts:
            parts = ['']
        parts[-1] = self.suggest_items[idx]
        self.query_var.set(' '.join(parts) + ' ')
        self._hide_suggest()
        self.query_entry.icursor('end')
        self.do_search()

    def do_search(self):
        q = self.query_var.get().strip()
        if len(q) < 2:
            self.stats_var.set('Введите минимум 2 символа')
            return
        self.stats_var.set('Поиск…')
        sort_key = self.current_sort_key()

        def worker():
            data = core.run_search(q, sort_key)
            self.root.after(0, lambda: self._apply_results(data))

        threading.Thread(target=worker, daemon=True).start()

    def _apply_results(self, data):
        for i in self.tree.get_children():
            self.tree.delete(i)
        self.results = data.get('results') or []
        if data.get('error'):
            self.stats_var.set(data['error'])
            self._set_snippet('')
            self.path_var.set('')
            return
        for idx, item in enumerate(self.results):
            ext = (item.get('ext') or '').lstrip('.') or '?'
            self.tree.insert(
                '', 'end', iid=str(idx),
                values=(
                    item.get('filename') or '',
                    ext,
                    item.get('size') or '',
                    item.get('mtime') or '',
                    item.get('author') or '',
                )
            )
        total = data.get('total') or 0
        t = data.get('time') or 0
        if total:
            self.stats_var.set('Найдено: %s · %s сек' % (total, t))
            self.tree.selection_set('0')
            self.tree.focus('0')
            self.on_select()
        else:
            self.stats_var.set('Ничего не найдено · %s сек' % t)
            self._set_snippet('Без кавычек — все слова (порядок не важен). В кавычках — точная фраза.')
            self.path_var.set('')

    def on_select(self, _event=None):
        item = self._selected_item()
        if not item:
            return
        self.path_var.set(item.get('path') or '')
        self._set_snippet(core.strip_snippet_html(item.get('snippet') or ''))

    def _set_snippet(self, text):
        self.snippet.configure(state='normal')
        self.snippet.delete('1.0', 'end')
        self.snippet.insert('1.0', text or '')
        self.snippet.configure(state='disabled')

    def _selected_item(self):
        sel = self.tree.selection()
        if not sel:
            return None
        try:
            idx = int(sel[0])
        except Exception:
            return None
        if 0 <= idx < len(self.results):
            return self.results[idx]
        return None

    def open_selected(self):
        item = self._selected_item()
        if not item:
            return
        ok, msg = core.open_file_path(item.get('path'))
        if not ok:
            messagebox.showwarning('Открытие', msg)

    def reveal_selected(self):
        item = self._selected_item()
        if not item:
            return
        ok, msg = core.reveal_in_explorer(item.get('path'))
        if not ok:
            messagebox.showwarning('Проводник', msg)

    def copy_selected(self):
        item = self._selected_item()
        if not item:
            return
        path = item.get('path') or ''
        self.root.clipboard_clear()
        self.root.clipboard_append(path)
        self.status_var.set('Путь скопирован')

    def refresh_status(self):
        if self._closing:
            return
        info = core.get_app_status()
        st = info.get('index') or {}
        if st.get('running'):
            self.status_var.set(
                'Индексация… просмотрено %s · +%s · БД %s МБ' % (
                    st.get('walked', 0), st.get('added', 0), info.get('db_size_mb', 0)
                )
            )
        else:
            self.status_var.set(
                'В индексе: %s файлов · БД %s МБ · v%s' % (
                    info.get('files_count', 0), info.get('db_size_mb', 0), info.get('version')
                )
            )
        self._status_after = self.root.after(3000, self.refresh_status)

    def _poll_show_signal(self):
        if self._closing:
            return
        if core.consume_show_signal():
            self.show_window()
        self.root.after(700, self._poll_show_signal)

    def show_window(self):
        try:
            self.root.deiconify()
            self.root.lift()
            self.root.attributes('-topmost', True)
            self.root.after(200, lambda: self.root.attributes('-topmost', False))
            self.query_entry.focus_set()
        except Exception:
            pass

    def hide_to_tray(self):
        # Если трея нет — обычный выход
        if self._tray is None and not core.IS_FROZEN:
            self.quit_app()
            return
        self.root.withdraw()
        self._hide_suggest()

    def quit_app(self):
        if self._closing:
            return
        self._closing = True
        try:
            if self._tray:
                self._tray.stop()
        except Exception:
            pass
        try:
            self.root.destroy()
        except Exception:
            pass
        os._exit(0)

    def show_help(self):
        text = (
            'Поиск\n'
            '• акт сверки — все слова, порядок не важен\n'
            '• "акт сверки" — точная фраза\n'
            '• догов — начало слова · вир — середина (одно слово)\n'
            '• тип:pdf · автор:Иванов · изменен:вчера · создан:2026\n\n'
            'База\n'
            'Используется file_index.db рядом с программой.\n'
            'Существующий индекс v4.3+ подходит — сканировать заново не нужно.\n\n'
            'Трей\n'
            'Закрытие окна сворачивает в трей. Выход — ПКМ по иконке → Выход.'
        )
        messagebox.showinfo('Справка', text)

    def open_settings(self):
        SettingsDialog(self)

    def attach_tray(self, tray):
        self._tray = tray

    def run(self):
        self.root.mainloop()


class SettingsDialog(object):
    def __init__(self, app):
        self.app = app
        self.win = tk.Toplevel(app.root)
        self.win.title('Настройки')
        self.win.geometry('640x520')
        self.win.transient(app.root)
        self.win.grab_set()

        info = core.get_app_status()
        pad = ttk.Frame(self.win, padding=12)
        pad.pack(fill='both', expand=True)
        pad.columnconfigure(0, weight=1)

        ttk.Label(pad, text='Папки для индексации (по одной на строку)').grid(row=0, column=0, sticky='w')
        self.folders = tk.Text(pad, height=8, wrap='none', font=('Consolas', 10))
        self.folders.grid(row=1, column=0, sticky='nsew', pady=(4, 8))
        pad.rowconfigure(1, weight=1)
        self.folders.insert('1.0', '\n'.join(info.get('folders') or []))

        row = ttk.Frame(pad)
        row.grid(row=2, column=0, sticky='ew')
        ttk.Button(row, text='Добавить папку…', command=self.add_folder).pack(side='left')

        grid = ttk.Frame(pad)
        grid.grid(row=3, column=0, sticky='ew', pady=(10, 0))
        for i in range(4):
            grid.columnconfigure(i, weight=1)

        ttk.Label(grid, text='Ночная индексация (ЧЧ:ММ)').grid(row=0, column=0, sticky='w')
        self.index_time = ttk.Entry(grid)
        self.index_time.insert(0, info.get('index_time') or '03:00')
        self.index_time.grid(row=1, column=0, sticky='ew', padx=(0, 8))

        ttk.Label(grid, text='Макс. PDF, МБ').grid(row=0, column=1, sticky='w')
        self.pdf_mb = ttk.Entry(grid)
        self.pdf_mb.insert(0, str(info.get('max_pdf_mb') or 150))
        self.pdf_mb.grid(row=1, column=1, sticky='ew', padx=(0, 8))

        ttk.Label(grid, text='Макс. страниц PDF').grid(row=0, column=2, sticky='w')
        self.pdf_pages = ttk.Entry(grid)
        self.pdf_pages.insert(0, str(info.get('max_pdf_pages') or 350))
        self.pdf_pages.grid(row=1, column=2, sticky='ew', padx=(0, 8))

        self.status = ttk.Label(
            pad,
            text='Файлов в индексе: %s · БД %s МБ' % (
                info.get('files_count', 0), info.get('db_size_mb', 0)
            )
        )
        self.status.grid(row=4, column=0, sticky='w', pady=(12, 0))

        note = ttk.Label(
            pad,
            text='Существующая file_index.db подходит. «Обновить индекс» — только новые/изменённые.\n'
                 '«Полная переиндексация» нужна только если схема устарела или сменились лимиты PDF.',
            justify='left'
        )
        note.grid(row=5, column=0, sticky='w', pady=(8, 0))

        btns = ttk.Frame(pad)
        btns.grid(row=6, column=0, sticky='ew', pady=(14, 0))
        ttk.Button(btns, text='Обновить индекс', command=lambda: self.reindex(False)).pack(side='left', padx=(0, 6))
        ttk.Button(btns, text='Полная переиндексация', command=lambda: self.reindex(True)).pack(side='left', padx=(0, 6))
        self.auto_btn = ttk.Button(btns, text='', command=self.toggle_autostart)
        self.auto_btn.pack(side='left', padx=(0, 6))
        self._auto = bool(info.get('autostart'))
        self._refresh_auto_btn()
        ttk.Button(btns, text='Сохранить', command=self.save).pack(side='right')
        ttk.Button(btns, text='Закрыть', command=self.win.destroy).pack(side='right', padx=(0, 6))

    def _refresh_auto_btn(self):
        self.auto_btn.configure(
            text='Отключить автозапуск' if self._auto else 'Включить автозапуск (в трей)'
        )

    def add_folder(self):
        path = filedialog.askdirectory(parent=self.win)
        if path:
            cur = self.folders.get('1.0', 'end').strip()
            if cur:
                self.folders.insert('end', '\n' + path)
            else:
                self.folders.insert('1.0', path)

    def save(self):
        lines = self.folders.get('1.0', 'end').splitlines()
        folders = [x.strip() for x in lines if x.strip()]
        try:
            pdf_mb = int(self.pdf_mb.get().strip() or '150')
        except Exception:
            pdf_mb = 150
        try:
            pdf_pages = int(self.pdf_pages.get().strip() or '350')
        except Exception:
            pdf_pages = 350
        cfg = {
            'folders': folders,
            'port': core.PORT,
            'bind': core.BIND_HOST,
            'index_time': self.index_time.get().strip() or '03:00',
            'reindex_token': getattr(core, 'REINDEX_TOKEN', '') or '',
            'max_pdf_mb': pdf_mb,
            'max_pdf_pages': pdf_pages,
        }
        # preserve other keys from disk
        try:
            if os.path.exists(core.CONFIG_PATH):
                import json
                with open(core.CONFIG_PATH, 'r', encoding='utf-8') as f:
                    old = json.load(f)
                if isinstance(old, dict):
                    old.update(cfg)
                    cfg = old
        except Exception:
            pass
        core.save_config(cfg)
        core.load_config()
        messagebox.showinfo('Настройки', 'Сохранено', parent=self.win)
        self.app.refresh_status()

    def reindex(self, full):
        if full:
            if not messagebox.askyesno(
                'Полная переиндексация',
                'Пересобрать весь индекс? Обычно не нужно, если база уже есть.',
                parent=self.win
            ):
                return
        core.start_reindex_async(full=full)
        messagebox.showinfo(
            'Индексация',
            'Запущена %s. Следите за строкой статуса.' % ('полная переиндексация' if full else 'обновление'),
            parent=self.win
        )
        self.app.refresh_status()

    def toggle_autostart(self):
        if self._auto:
            ok, msg = core.uninstall_autostart()
        else:
            ok, msg = core.install_autostart()
        self._auto = core.autostart_status()
        self._refresh_auto_btn()
        messagebox.showinfo('Автозапуск', msg if msg else ('OK' if ok else 'Ошибка'), parent=self.win)


def run_gui(start_hidden=False, use_tray=True):
    app = OfficeSearchApp(start_hidden=start_hidden)
    tray = None
    if use_tray and sys.platform == 'win32':
        tray = core.TrayController(
            on_open=lambda: app.root.after(0, app.show_window),
            on_exit=lambda: app.root.after(0, app.quit_app),
        )
        tray.start()
        app.attach_tray(tray)
    core.log('GUI запущено (hidden=%s)' % start_hidden)
    app.run()
    return 0
