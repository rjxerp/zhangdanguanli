# -*- coding: utf-8 -*-
"""
账单信息 v1.8（中文首拼+数字自然序排序）
作者：吾已 (lymin_li@qq.com)
更新日期：2025-08-02
"""

import pandas as pd
from datetime import datetime, timedelta, date
import os
import tkinter as tk
from tkinter import messagebox, ttk, filedialog
import winreg as reg
import winshell
from win32com.client import Dispatch
from plyer import notification
from calendar import monthrange

try:
    from tkcalendar import Calendar
except ImportError:
    raise SystemExit("请先运行  pip install tkcalendar")

# 中文首拼排序依赖
try:
    from pypinyin import lazy_pinyin
except ImportError:
    raise SystemExit("请先运行  pip install pypinyin")

DATE_FMT = "%Y-%m-%d"
excel_file = os.path.join(os.path.dirname(os.path.abspath(__file__)), '账单信息.xlsx')

# ---------- 日期计算器 ----------
class DateCalcWindow(tk.Toplevel):
    def __init__(self, parent):
        super().__init__(parent)
        self.title("日期计算器")
        self.geometry("360x260")
        self.resizable(False, False)
        self.configure(bg="#f5f5f5")
        try:
            self.iconbitmap('001.ico')
        except tk.TclError:
            pass
        self.create_widgets()
        self.bind("<Return>", lambda e: self.calc_delta())
        self.set_month_start_end()

    def set_month_start_end(self):
        today = datetime.today()
        first_day = today.replace(day=1)
        last_day = (first_day.replace(month=first_day.month % 12 + 1, day=1)
                    - timedelta(days=1))
        self.start.set(first_day.strftime(DATE_FMT))
        self.end.set(last_day.strftime(DATE_FMT))

    def create_widgets(self):
        frm = ttk.Frame(self, padding=15)
        frm.pack(fill="both", expand=True)
        ttk.Label(frm, text="起始日期", width=10, anchor="e").grid(row=0, column=0, sticky="e", padx=4, pady=4)
        self.start = tk.StringVar()
        ttk.Entry(frm, textvariable=self.start, width=22).grid(row=0, column=1, sticky="w", padx=2)
        ttk.Button(frm, text="📅 选择", width=8,
                   command=lambda: self.pick_date(self.start)).grid(row=0, column=2, padx=4)

        ttk.Label(frm, text="终止日期", width=10, anchor="e").grid(row=1, column=0, sticky="e", padx=4, pady=4)
        self.end = tk.StringVar()
        ttk.Entry(frm, textvariable=self.end, width=22).grid(row=1, column=1, sticky="w", padx=2)
        ttk.Button(frm, text="📅 选择", width=8,
                   command=lambda: self.pick_date(self.end)).grid(row=1, column=2, padx=4)

        ttk.Label(frm, text="偏移天数", width=10, anchor="e").grid(row=2, column=0, sticky="e", padx=4, pady=4)
        self.offset = tk.IntVar()
        ttk.Entry(frm, textvariable=self.offset, width=12).grid(row=2, column=1, sticky="w", padx=4)

        btn_bar = ttk.Frame(frm)
        btn_bar.grid(row=3, column=0, columnspan=3, pady=12)
        ttk.Button(btn_bar, text="🧮 计算间隔", command=self.calc_delta).pack(side="left", padx=6)
        ttk.Button(btn_bar, text="➕ 偏移计算", command=self.calc_shift).pack(side="left", padx=6)
        ttk.Button(btn_bar, text="🔄 重置", command=self.reset).pack(side="left", padx=6)

        self.result = tk.StringVar(value="请选择计算方式")
        result_entry = ttk.Entry(frm, textvariable=self.result, font=("Segoe UI", 12, "bold"),
                                 state="readonly", justify="center", width=30)
        result_entry.grid(row=4, column=0, columnspan=3, pady=8)

    def pick_date(self, var):
        top = tk.Toplevel(self)
        top.title("选择日期")
        top.grab_set()
        today = datetime.today()
        cal = Calendar(top, selectmode="day", year=today.year, month=today.month, day=today.day)
        cal.pack(padx=10, pady=10)
        ttk.Button(top, text="✅ 确定",
                   command=lambda: var.set(cal.selection_get().strftime(DATE_FMT)) or top.destroy()).pack(pady=5)

    def _parse(self, s):
        try:
            return datetime.strptime(s, DATE_FMT).date()
        except ValueError:
            return None

    def calc_delta(self):
        d1, d2 = self._parse(self.start.get()), self._parse(self.end.get())
        if d1 is None or d2 is None:
            messagebox.showerror("❌ 格式错误", "日期格式应为 yyyy-mm-dd！")
            return
        y, m, d = (lambda d1, d2: (d2.year - d1.year, d2.month - d1.month, d2.day - d1.day))(d1, d2)
        if d < 0:
            m -= 1
            last = (datetime(d2.year, d2.month, 1) - timedelta(days=1)).day
            d += last
        if m < 0:
            y -= 1
            m += 12
        self.result.set(f"间隔：{y} 年 {m} 个月 {d} 天")

    def calc_shift(self):
        d = self._parse(self.start.get())
        if d is None:
            messagebox.showerror("❌ 格式错误", "起始日期格式错误！")
            return
        days = self.offset.get()
        new = d + timedelta(days=days)
        self.result.set(f"{days:+d} 天后 → {new}")

    def reset(self):
        self.start.set("")
        self.end.set("")
        self.offset.set(0)
        self.result.set("请选择计算方式")

# ---------- 主业务 ----------
def _prev_month_same_day(day: int, cur: date) -> date:
    prev_m = cur.month - 1
    prev_y = cur.year
    if prev_m == 0:
        prev_m = 12
        prev_y -= 1
    max_day = monthrange(prev_y, prev_m)[1]
    return date(prev_y, prev_m, min(day, max_day))

def _next_month_same_day(day: int, cur: date) -> date:
    next_m = cur.month + 1
    next_y = cur.year
    if next_m > 12:
        next_m = 1
        next_y += 1
    max_day = monthrange(next_y, next_m)[1]
    return date(next_y, next_m, min(day, max_day))

def check_lease_deadlines(days=30, filter_type=0):
    try:
        if not os.path.exists(excel_file):
            raise FileNotFoundError(f"未找到文件：{excel_file}")
        df = pd.read_excel(excel_file)

        numeric_cols = ['账单金额', '总额度', '可用额度', '未出账单']
        for col in numeric_cols:
            if col in df.columns:
                df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)

        today = date.today()
        records = []

        for _, r in df.iterrows():
            name   = str(r.get('账户名称', ''))
            bill   = r.get('账单日')
            repay  = r.get('还款日')
            money  = float(r.get('账单金额', 0))
            total  = float(r.get('总额度', 0))
            avail  = float(r.get('可用额度', 0))
            unbill = float(r.get('未出账单', 0))

            def _day(val):
                if pd.isna(val):
                    return None
                try:
                    return int(float(val))
                except (ValueError, TypeError):
                    return None

            bill_day  = _day(bill)
            repay_day = _day(repay)
            if bill_day is None or repay_day is None:
                continue

            max_cur = monthrange(today.year, today.month)[1]
            bill_date = date(today.year, today.month, min(bill_day, max_cur))
            repay_date = date(today.year, today.month, min(repay_day, max_cur))

            if bill_date > today:
                bill_date = _prev_month_same_day(bill_day, today)
            if repay_date < today:
                repay_date = _next_month_same_day(repay_day, today)

            # 计算“当月账单日”
            cur_bill_date = date(today.year, today.month, min(bill_day, max_cur))
            if cur_bill_date < today:
                cur_bill_date = _next_month_same_day(bill_day, today)

            d_bill = (cur_bill_date - today).days
            d_repay = (repay_date - today).days

            if not (0 <= d_bill <= days or 0 <= d_repay <= days):
                continue

            records.append({
                'No.': 0,
                '账户名称': name,
                '账单金额': money,
                '账单日': bill_date,
                '当月账单日': cur_bill_date,      # 新增列
                '距账单日/天': d_bill,
                '还款日': repay_date,
                '距还款日/天': d_repay,
                '总额度': total,
                '可用额度': avail,
                '未出账单': unbill
            })

        if filter_type == 1:
            records.sort(key=lambda x: x['当月账单日'])
        elif filter_type == 2:
            records.sort(key=lambda x: x['距还款日/天'])
        else:
            records.sort(key=lambda x: ''.join(lazy_pinyin(x['账户名称'], style=0)).lower())
        for idx, rec in enumerate(records, 1):
            rec['No.'] = idx

        if records:
            records.append({
                'No.': f'共 {len(records)} 条',
                '账户名称': '',
                '账单金额': sum(r['账单金额'] for r in records),
                '账单日': None,
                '当月账单日': None,               # 新增列
                '距账单日/天': 0,
                '还款日': None,
                '距还款日/天': 0,
                '总额度': sum(r['总额度'] for r in records),
                '可用额度': sum(r['可用额度'] for r in records),
                '未出账单': sum(r['未出账单'] for r in records)
            })

        notify = [r for r in records
                  if 0 <= r['距账单日/天'] <= 7 or 0 <= r['距还款日/天'] <= 7]
        if notify:
            msg = "\n".join([f"{r['账户名称']} ：剩{min(r['距账单日/天'], r['距还款日/天'])}天"
                             for r in notify[:5]])
            notification.notify(title="还款日到期提醒：", message=msg,
                                app_name="账单管理", timeout=8)

        return records
    except Exception as e:
        messagebox.showerror("读取数据失败", str(e))
        return []

# ---------- 启动 ----------
def add_to_startup_registry():
    bat_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "start_tixing.bat")
    key = r"Software\Microsoft\Windows\CurrentVersion\Run"
    try:
        with reg.OpenKey(reg.HKEY_CURRENT_USER, key, 0, reg.KEY_SET_VALUE) as reg_key:
            reg.SetValueEx(reg_key, "MenMianTiXing", 0, reg.REG_SZ, bat_path)
        messagebox.showinfo("✅ 开机自启", "已添加到注册表启动项！")
    except Exception as e:
        messagebox.showerror("❌ 开机自启", f"添加失败：{e}")

def remove_from_startup_registry():
    key = r"Software\Microsoft\Windows\CurrentVersion\Run"
    try:
        with reg.OpenKey(reg.HKEY_CURRENT_USER, key, 0, reg.KEY_SET_VALUE) as reg_key:
            reg.DeleteValue(reg_key, "MenMianTiXing")
        messagebox.showinfo("✅ 开机自启", "已从注册表启动项移除！")
    except FileNotFoundError:
        messagebox.showwarning("⚠️ 开机自启", "当前未在注册表启动项中。")
    except Exception as e:
        messagebox.showerror("❌ 开机自启", f"移除失败：{e}")

def add_to_startup_folder():
    bat_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "start_tixing.bat")
    startup = winshell.startup()
    link_path = os.path.join(startup, "账单管理.lnk")
    shell = Dispatch('WScript.Shell')
    shortcut = shell.CreateShortCut(link_path)
    shortcut.Targetpath = bat_path
    shortcut.WorkingDirectory = os.path.dirname(bat_path)
    shortcut.save()
    messagebox.showinfo("✅ 开机自启", "已添加到「启动」文件夹！")

# ---------- 主窗口 ----------
def show_alert_window(rows):
    root = tk.Tk()
    root.attributes('-topmost', False)
    root.title("到期提醒")
    root.geometry("950x600")
    try:
        root.iconbitmap('001.ico')
    except:
        pass

    # ---------- 样式：青色行分隔线 ----------
    style = ttk.Style(root)
    style.theme_use('clam')
    style.configure('Treeview',
                    background='white',
                    foreground='black',
                    rowheight=22,
                    fieldbackground='white',
                    lightcolor='#00BFFF',
                    darkcolor='#00BFFF')

    menubar = tk.Menu(root)
    tool_menu = tk.Menu(menubar, tearoff=0)

    def select_excel_and_refresh():
        global excel_file
        file_path = filedialog.askopenfilename(
            title="选择Excel文件",
            filetypes=[("Excel 文件", "*.xlsx"), ("Excel 97-2003 文件", "*.xls")])
        if file_path:
            excel_file = file_path
            path_lbl.config(text=f"☛ 当前数据源：{excel_file}")
            refresh_table(days_var.get())

    def export_xlsx():
        try:
            data = [tree.item(iid, 'values')
                    for iid in tree.get_children()
                    if tree.item(iid, 'values')[0] not in ('', '合计')]
            if not data:
                messagebox.showwarning("⚠️ 提示", "没有可导出的数据！")
                return
            cols = ('No.', '账户名称', '账单金额', '账单日', '当月账单日', '距账单日/天',
                    '还款日', '距还款日/天', '总额度', '可用额度', '未出账单')
            df_out = pd.DataFrame(data, columns=cols)
            file_name = f'提醒结果_{datetime.now():%Y%m%d_%H%M%S}.xlsx'
            df_out.to_excel(file_name, index=False)
            messagebox.showinfo("✅ 完成", f"已导出到 {file_name}")
            os.startfile(file_name)
        except Exception as e:
            messagebox.showerror("❌ 导出失败", str(e))

    def generate_info():
        selected = tree.selection()
        if not selected:
            messagebox.showwarning("⚠️ 提示", "请先选择一条记录！")
            return
        values = tree.item(selected[0], 'values')
        if values[0] in ('', '合计'):
            messagebox.showwarning("⚠️ 提示", "请选择有效的数据行！")
            return
        name, money, bill, cur_bill, repay = values[1], values[2], values[3], values[4], values[6]
        msg = (f"💳 {name}\n"
               f"💰 账单：{money} 元\n"
               f"📅 出账：{cur_bill} | 💸 还款：{repay}\n"
               f"⚠️ 请勿逾期！")
        root.clipboard_clear()
        root.clipboard_append(msg)
        messagebox.showinfo("✅ 成功", "提醒信息已复制到剪贴板！")

    def open_date_calc():
        DateCalcWindow(root)

    tool_menu.add_command(label="📂 选择Excel", command=select_excel_and_refresh)
    tool_menu.add_separator()
    tool_menu.add_command(label="📊 导出Excel", command=export_xlsx)
    tool_menu.add_separator()
    tool_menu.add_command(label="📢 生成信息", command=generate_info)
    tool_menu.add_separator()
    tool_menu.add_command(label="🧮 日期计算器", command=open_date_calc)
    menubar.add_cascade(label="工具", menu=tool_menu)

    settings_menu = tk.Menu(menubar, tearoff=0)
    settings_menu.add_command(label="🔑 设为注册表开机自启", command=add_to_startup_registry)
    settings_menu.add_command(label="❌ 取消注册表开机自启", command=remove_from_startup_registry)
    settings_menu.add_command(label="📁 添加到启动文件夹", command=add_to_startup_folder)
    settings_menu.add_separator()

    def open_source_excel():
        if os.path.exists(excel_file):
            os.startfile(excel_file)
        else:
            messagebox.showerror("❌ 文件不存在", f"找不到当前数据源文件：{excel_file}")

    settings_menu.add_command(label="📂 打开源数据Excel表", command=open_source_excel)
    menubar.add_cascade(label="设置", menu=settings_menu)

    about_menu = tk.Menu(menubar, tearoff=0)
    about_menu.add_command(
        label="❓ 关于本程序",
        command=lambda: messagebox.showinfo(
            "关于",
            "账单信息 v1.8\n"
            "作者：吾已\n"
            "邮箱：lymin_li@qq.com\n"
            "日期：2026-01-26"))
    menubar.add_cascade(label="关于", menu=about_menu)
    root.config(menu=menubar)

    main = ttk.Frame(root, padding=10)
    main.pack(fill='both', expand=True)

    ttk.Label(main, text=" 账单信息窗口", font=("Arial", 12, "bold")).pack(pady=(0, 5))
    time_lbl = ttk.Label(main, font=("Arial", 11, "bold"), foreground="red")
    time_lbl.pack(pady=(0, 8))

    def tick():
        time_lbl.config(text=datetime.now().strftime("%Y年%m月%d日 %H:%M:%S"))
        root.after(1000, tick)
    tick()

    top_frame = ttk.Frame(main)
    top_frame.pack(pady=(0, 5))

    sub1 = ttk.Frame(top_frame)
    sub1.pack(fill='x')

    ttk.Button(sub1, text="📂 选择Excel", command=select_excel_and_refresh).pack(side=tk.LEFT, padx=5)
    ttk.Label(sub1, text="提前提醒天数：").pack(side=tk.LEFT)
    days_var = tk.IntVar(value=30)
    ttk.Entry(sub1, textvariable=days_var, width=5).pack(side=tk.LEFT, padx=5)
    ttk.Button(sub1, text="🔄 刷新", command=lambda: refresh_table(days_var.get())).pack(side=tk.LEFT, padx=5)

    filter_frame = ttk.Frame(sub1)
    filter_frame.pack(side=tk.LEFT, padx=(10, 5))
    ttk.Label(filter_frame, text="排序方式：").pack(side=tk.LEFT)
    filter_var = tk.IntVar(value=0)
    for txt, val in (("账户名称", 0), ("按账单日", 1), ("按还款日", 2)):
        ttk.Radiobutton(filter_frame, text=txt, variable=filter_var,
                        value=val, command=lambda: refresh_table(days_var.get())).pack(side=tk.LEFT)

    ttk.Button(sub1, text="📊 导出Excel", command=export_xlsx).pack(side=tk.LEFT, padx=5)
    ttk.Button(sub1, text="📢 生成信息", command=generate_info).pack(side=tk.LEFT, padx=5)

    sub2 = ttk.Frame(top_frame)
    sub2.pack(fill='x', pady=(3, 0))
    path_lbl = ttk.Label(sub2, text=f"☛ 当前数据源：{excel_file}", foreground="blue")
    path_lbl.pack(side=tk.LEFT, padx=5)

    cols = ('No.', '账户名称', '账单金额', '账单日', '当月账单日', '距账单日/天',
            '还款日', '距还款日/天', '总额度', '可用额度', '未出账单')
    tree_frame = ttk.Frame(main)
    tree_frame.pack(fill='both', expand=True, pady=(5, 0))

    v_scroll = ttk.Scrollbar(tree_frame, orient='vertical')
    v_scroll.pack(side='right', fill='y')

    border_style = ttk.Style()
    border_style.configure('Border.TFrame', background='#555555')
    border_frame = ttk.Frame(tree_frame, style='Border.TFrame')
    border_frame.pack(side='left', fill='both', expand=True, padx=1, pady=1)

    tree = ttk.Treeview(border_frame, columns=cols, show='headings', height=15,
                        yscrollcommand=v_scroll.set)
    tree.pack(fill='both', expand=True, padx=1, pady=1)
    v_scroll.config(command=tree.yview)

    tree.tag_configure('yellow', background='#FFFFE0')
    tree.tag_configure('total', background='#E6F7FF', font=('Arial', 10, 'bold'))

    col_width = {'No.': 60, '账户名称': 80, '账单金额': 80,
                 '账单日': 80, '当月账单日': 80, '距账单日/天': 80,
                 '还款日': 80, '距还款日/天': 80,
                 '总额度': 80, '可用额度': 80, '未出账单': 80}
    col_anchor = {'No.': 'center', '账户名称': 'w', '账单金额': 'e',
                  '账单日': 'center', '当月账单日': 'center', '距账单日/天': 'center',
                  '还款日': 'center', '距还款日/天': 'center',
                  '总额度': 'e', '可用额度': 'e', '未出账单': 'e'}
    for c in cols:
        tree.heading(c, text=c)
        tree.column(c, width=col_width[c], anchor=col_anchor[c])

    def on_right_release(event):
        if not tree.selection():
            return
        menu = tk.Menu(root, tearoff=0)

        def copy_with_header():
            headers = [tree.heading(col, 'text') for col in cols]
            lines = ['\t'.join(headers)]
            lines += ['\t'.join(tree.item(iid, 'values')) for iid in tree.selection()]
            root.clipboard_clear()
            root.clipboard_append('\n'.join(lines))

        def copy_without_header():
            lines = ['\t'.join(tree.item(iid, 'values')) for iid in tree.selection()]
            root.clipboard_clear()
            root.clipboard_append('\n'.join(lines))

        menu.add_command(label="📋 复制含标题", command=copy_with_header)
        menu.add_command(label="📄 仅复制数据行", command=copy_without_header)
        menu.tk_popup(event.x_root, event.y_root)
        root.after(1500, menu.destroy)
    tree.bind('<ButtonRelease-3>', on_right_release)

    def refresh_table(days):
        for item in tree.get_children():
            tree.delete(item)
        rows = check_lease_deadlines(days, filter_var.get())
        for r in rows:
            if isinstance(r['账单日'], date):
                tree.insert('', 'end', values=(
                    r['No.'],
                    r['账户名称'],
                    f"{r['账单金额']:,.2f}",
                    r['账单日'].strftime('%Y-%m-%d'),
                    r['当月账单日'].strftime('%Y-%m-%d'),
                    r['距账单日/天'],
                    r['还款日'].strftime('%Y-%m-%d'),
                    r['距还款日/天'],
                    f"{r['总额度']:,.2f}",
                    f"{r['可用额度']:,.2f}",
                    f"{r['未出账单']:,.2f}"
                ), tags=('yellow',))
            else:
                tree.insert('', 'end', values=(
                    r['No.'],
                    r['账户名称'],
                    f"{r['账单金额']:,.2f}",
                    '', '', '', '', '',
                    f"{r['总额度']:,.2f}",
                    f"{r['可用额度']:,.2f}",
                    f"{r['未出账单']:,.2f}"
                ), tags=('total',))

    refresh_table(days_var.get())

    ttk.Button(main, text="❌ 关闭", command=root.destroy).pack(pady=5)
    ttk.Label(main, text="设计者：吾已 (lymin_li@qq.com) 2026年01月26日",
              font=("Arial", 8), foreground="gray").pack(pady=(5, 0))

    root.mainloop()

if __name__ == "__main__":
    bat_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "start_tixing.bat")
    if not os.path.exists(bat_path):
        with open(bat_path, 'w', encoding='ansi') as f:
            f.write('@echo off\n')
            f.write('cd /d "{}"\n'.format(os.path.dirname(os.path.abspath(__file__))))
            f.write('python "{}"\n'.format(os.path.abspath(__file__)))
            f.write('pause\n')
    show_alert_window([])