"""Sample chooser, background analysis and review dialog for the desktop GUI."""
import json
import os
from queue import Queue, Empty
import threading
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from wfp_cli import normalize_config
from wfp_extract import LABELS, current_value, display, extract


def defaults(gui):
    if os.path.isfile(gui.default_config_path):
        try:
            with open(gui.default_config_path, encoding='utf-8-sig') as f:
                config = normalize_config(json.load(f))
            for key in LABELS:
                display(key, current_value(config, key))
            return config, '已保存的默认配置'
        except (OSError, KeyError, TypeError, ValueError) as exc:
            gui.log_to_debug_window(f'默认配置读取失败，回退到内置默认：{exc}')
    return gui.default_params.copy(), '内置默认配置'


def choose(gui):
    if gui.is_processing:
        return
    paths = filedialog.askopenfilenames(parent=gui.master, title='选择一份或多份同类公文作为样本',
                                        filetypes=[('公文样本', ('*.docx', '*.doc', '*.wps')),
                                                   ('所有文件', '*')])
    if not paths:
        return
    window = tk.Toplevel(gui.master)
    window.title('正在提取样本格式')
    window.transient(gui.master)
    window.grab_set()
    status = tk.StringVar(window, '正在准备…')
    ttk.Label(window, textvariable=status, wraplength=440).pack(padx=20, pady=12)
    bar = ttk.Progressbar(window, maximum=len(paths), length=380)
    bar.pack(padx=20)
    events = Queue()
    stopped = threading.Event()

    def cancel():
        stopped.set()
        status.set('正在等待当前文档处理完毕…')
        stop.configure(state='disabled')

    stop = ttk.Button(window, text='取消', command=cancel)
    stop.pack(pady=12)
    window.protocol('WM_DELETE_WINDOW', cancel)

    def worker():
        try:
            report = extract(paths, cancelled=stopped.is_set,
                             progress=lambda *args: events.put(('progress', args)),
                             log=lambda msg: events.put(('log', msg)))
            events.put(('done', report))
        except Exception as exc:
            events.put(('error', str(exc)))

    def poll():
        while True:
            try:
                kind, data = events.get_nowait()
            except Empty:
                window.after(80, poll)
                return
            if kind == 'log':
                gui.log_to_debug_window(data)
            elif kind == 'progress':
                i, total, name = data
                bar['value'] = i - 1
                if not stopped.is_set():
                    status.set(f'正在分析 {i}/{total}   {name}')
            else:
                gui.is_processing = False
                window.destroy()
                if stopped.is_set():
                    gui.log_to_debug_window('已取消样本分析，设置未改变。')
                    return
                if kind == 'error':
                    messagebox.showerror('提取失败', data, parent=gui.master)
                    return
                for error in data.errors:
                    gui.log_to_debug_window('样本跳过 ' + error)
                if not data.samples:
                    messagebox.showwarning('没有可用样本', '\n'.join(data.errors[:3]), parent=gui.master)
                    return
                Preview(gui, data)
                return

    gui.is_processing = True
    threading.Thread(target=worker, daemon=True).start()
    window.after(80, poll)


def _check_images(master, size):
    """Use Tk pixels so the box and tick do not depend on installed symbol fonts."""
    images = {}
    border = max(1, round(size / 14))
    for state, edge, fill in (('on', '#1553a0', '#156bd1'),
                              ('off', '#526578', '#ffffff'),
                              ('disabled', '#b9c2cc', '#e9edf1')):
        icon = tk.PhotoImage(master=master, width=size, height=size)
        icon.put(edge, to=(0, 0, size, size))
        icon.put(fill, to=(border, border, size-border, size-border))
        if state == 'on':
            # Two joined strokes with a longer ascending arm.
            for x in range(round(size*.17), round(size*.84)):
                y = round(size*.69 - abs(x - size*.40))
                icon.put('#ffffff', to=(x, y-border, x+1, y+border+1))
        elif state == 'disabled':
            icon.put('#96a2af', to=(size//4, size//2-border, size-size//4, size//2+border))
        images[state] = icon
    return images


class Preview:
    def __init__(self, gui, report):
        self.gui, self.report = gui, report
        self.base, source = defaults(gui)
        self.recommended = {k for k in LABELS if report.candidate(k)[1] == '推荐'}
        self.selected = self.recommended.copy()
        self.window = win = tk.Toplevel(gui.master)
        win.title('从样本文档提取格式（实验性）')
        win.transient(gui.master)
        win.grab_set()
        width = min(900, int(win.winfo_screenwidth() * .92))
        height = min(660, int(win.winfo_screenheight() * .82))
        win.geometry(f'{width}x{height}')
        win.columnconfigure(0, weight=1)
        win.rowconfigure(1, weight=1)
        summary = (f'有效 {len(report.samples)} 份    重复 {len(report.duplicates)} 份    '
                   f'跳过 {len(report.errors)} 份（详见日志）\n'
                   f'应用时未选项使用{source}，会替换当前未保存的修改。点击首列或按空格切换。')
        if report.converted:
            summary += f'\n{len(report.converted)} 份旧格式经转换后读取，请复核转换带来的样式变化。'
        ttk.Label(win, text=summary, wraplength=width-28).grid(row=0, column=0, sticky='w', padx=10, pady=8)
        frame = ttk.Frame(win)
        frame.grid(row=1, column=0, sticky='nsew', padx=10)
        frame.rowconfigure(0, weight=1)
        frame.columnconfigure(0, weight=1)
        # Tk 8.6 only supports row images in the tree column. Remove its disclosure
        # indicator locally so the whole first column is a centered click target.
        style = ttk.Style(win)
        lines = int(win.tk.call('font', 'metrics', 'TkDefaultFont', '-linespace'))
        size = max(14, win.winfo_pixels('12p'))
        self.icons = _check_images(win, size)
        style.configure('Sample.Treeview', rowheight=max(lines + 6, size + 8))
        style.layout('Sample.Treeview.Item', [('Treeitem.image', {'sticky': ''})])
        columns = ('option', 'base', 'value', 'votes', 'state')
        self.tree = tree = ttk.Treeview(frame, columns=columns, show='tree headings',
                                         style='Sample.Treeview', selectmode='browse')
        tree.heading('#0', text='应用')
        pick_width = max(52, size * 3)
        tree.column('#0', width=pick_width, minwidth=pick_width, stretch=False)
        for key, title, size in zip(columns, ('选项', '默认值', '候选值', '支持/有效', '判断'),
                                    (150, 170, 170, 94, 88)):
            tree.heading(key, text=title)
            tree.column(key, width=size, minwidth=size, stretch=key in ('base', 'value', 'option'))
        ys = ttk.Scrollbar(frame, command=tree.yview)
        xs = ttk.Scrollbar(frame, orient='horizontal', command=tree.xview)
        tree.configure(yscrollcommand=ys.set, xscrollcommand=xs.set)
        tree.grid(row=0, column=0, sticky='nsew')
        ys.grid(row=0, column=1, sticky='ns')
        xs.grid(row=1, column=0, sticky='ew')
        self.details = tk.StringVar(win, '选择一行查看投票详情。表格、附件和数字字体等功能开关沿用默认设置。')
        ttk.Label(win, textvariable=self.details, wraplength=width-28).grid(row=2, column=0, sticky='w', padx=10, pady=6)
        actions = ttk.Frame(win)
        actions.grid(row=3, column=0, sticky='ew', padx=10, pady=(0, 10))
        ttk.Button(actions, text='选择推荐项', command=lambda: self.select(self.recommended)).pack(side='left')
        ttk.Button(actions, text='全部取消', command=lambda: self.select(set())).pack(side='left', padx=5)
        ttk.Button(actions, text='应用配置', command=self.apply).pack(side='right')
        ttk.Button(actions, text='取消', command=win.destroy).pack(side='right', padx=5)
        for key, title in LABELS.items():
            value, state = report.candidate(key)
            votes = report.votes(key)
            ratio = f'{max(votes.values())}/{sum(votes.values())}' if votes else '—'
            tree.insert('', 'end', iid=key, values=(title, display(key, current_value(self.base, key)),
                                                     display(key, value), ratio, state))
        self.select(self.selected)
        tree.bind('<Button-1>', self.click)
        tree.bind('<Motion>', self.hover)
        tree.bind('<Leave>', lambda event: tree.configure(cursor=''))
        tree.bind('<space>', lambda event: self.toggle(tree.focus()))
        tree.bind('<<TreeviewSelect>>', self.describe)

    def describe(self, event):
        key = self.tree.focus()
        if key:
            self.details.set((LABELS[key] + '  ' + self.report.describe(key))[:160])

    def select(self, keys):
        self.selected = set(keys)
        for key in LABELS:
            enabled = self.report.candidate(key)[0] is not None
            state = ('on' if key in keys else 'off') if enabled else 'disabled'
            self.tree.item(key, image=self.icons[state])

    def toggle(self, key):
        if key and self.report.candidate(key)[0] is not None:
            self.select(self.selected ^ {key})

    def pick_at(self, event):
        if self.tree.identify_region(event.x, event.y) == 'tree':
            return self.tree.identify_row(event.y)

    def hover(self, event):
        key = self.pick_at(event)
        active = key and self.report.candidate(key)[0] is not None
        self.tree.configure(cursor='hand2' if active else '')
        if active:
            return 'break'  # The default Treeview motion handler resets the cursor.

    def click(self, event):
        self.toggle(self.pick_at(event))

    def apply(self):
        if not self.selected:
            messagebox.showinfo('未选择格式', '请勾选至少一个候选项，或取消并保留当前设置。', parent=self.window)
            return
        self.gui._apply_config(self.report.config(self.base, self.selected))
        self.gui.log_to_debug_window(f'已应用 {len(self.selected)} 项样本格式，未覆盖默认配置文件。')
        self.window.destroy()
