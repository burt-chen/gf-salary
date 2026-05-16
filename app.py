#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
import threading
import csv
import json
import ssl
import smtplib
import shutil
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email.mime.text import MIMEText
from email import encoders
from pathlib import Path
from datetime import datetime
import sys

try:
    import openpyxl
    import openpyxl.styles
    EXCEL_AVAILABLE = True
except ImportError:
    EXCEL_AVAILABLE = False


def get_app_dir():
    if getattr(sys, 'frozen', False):
        return Path(sys.executable).parent
    return Path(__file__).parent


# ──────────────────────────────────────────────────────────────
#  員工新增/編輯 對話框
# ──────────────────────────────────────────────────────────────

class EmployeeDialog(tk.Toplevel):
    def __init__(self, parent, title, employee=None):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.result = None

        self.id_var   = tk.StringVar(value=employee.get('id', '')           if employee else '')
        self.name_var = tk.StringVar(value=employee.get('name', '')         if employee else '')
        self.eng_var  = tk.StringVar(value=employee.get('english_name', '') if employee else '')
        self.mail_var = tk.StringVar(value=employee.get('email', '')        if employee else '')

        f = ttk.Frame(self, padding=20)
        f.pack(fill='both', expand=True)
        fields = [
            ("員工編號：", self.id_var),
            ("姓　　名：", self.name_var),
            ("英文名：",   self.eng_var),
            ("Email：",    self.mail_var),
        ]
        for r, (lbl, var) in enumerate(fields):
            ttk.Label(f, text=lbl).grid(row=r, column=0, sticky='e', padx=6, pady=5)
            ttk.Entry(f, textvariable=var, width=30).grid(row=r, column=1, padx=4, pady=5)

        bf = ttk.Frame(f)
        bf.grid(row=len(fields), column=0, columnspan=2, pady=(12, 0))
        ttk.Button(bf, text="確定", command=self._ok, width=10).pack(side='left', padx=6)
        ttk.Button(bf, text="取消", command=self.destroy, width=10).pack(side='left', padx=6)

        self.grab_set()
        self.transient(parent)
        self.update_idletasks()
        px, py = parent.winfo_x(), parent.winfo_y()
        pw, ph = parent.winfo_width(), parent.winfo_height()
        w, h = self.winfo_width(), self.winfo_height()
        self.geometry(f'+{px + (pw - w) // 2}+{py + (ph - h) // 2}')
        self.wait_window()

    def _ok(self):
        emp_id = self.id_var.get().strip()
        name   = self.name_var.get().strip()
        if not emp_id:
            messagebox.showwarning("提示", "員工編號不能為空", parent=self)
            return
        if not name:
            messagebox.showwarning("提示", "姓名不能為空", parent=self)
            return
        self.result = {
            'id':           emp_id,
            'name':         name,
            'english_name': self.eng_var.get().strip(),
            'email':        self.mail_var.get().strip(),
        }
        self.destroy()


# ──────────────────────────────────────────────────────────────
#  主應用程式
# ──────────────────────────────────────────────────────────────

class PDFSalaryTool:
    def __init__(self):
        self.root = tk.Tk()
        self.root.title("薪資單批處理工具")
        self.root.geometry("1020x760")
        self.root.minsize(900, 640)

        self.config_file = get_app_dir() / "settings.json"
        self.emp_file    = get_app_dir() / "employees.json"
        self.settings    = self._load_settings()
        self.employees   = self._load_employees()

        self._setup_styles()
        self._build_ui()
        self._center_window()

    # ── Style ──────────────────────────────────────────────

    def _setup_styles(self):
        s = ttk.Style()
        s.theme_use('clam')
        s.configure('TNotebook.Tab',    font=('Microsoft JhengHei', 10), padding=[12, 5])
        s.configure('TButton',          font=('Microsoft JhengHei', 10))
        s.configure('TLabel',           font=('Microsoft JhengHei', 10))
        s.configure('TEntry',           font=('Microsoft JhengHei', 10))
        s.configure('Treeview',         font=('Microsoft JhengHei', 9), rowheight=26)
        s.configure('Treeview.Heading', font=('Microsoft JhengHei', 10, 'bold'))

    def _center_window(self):
        self.root.update_idletasks()
        w, h = self.root.winfo_width(), self.root.winfo_height()
        x = (self.root.winfo_screenwidth()  - w) // 2
        y = (self.root.winfo_screenheight() - h) // 2
        self.root.geometry(f'{w}x{h}+{x}+{y}')

    # ── Persistence ────────────────────────────────────────

    def _load_settings(self):
        if self.config_file.exists():
            try:
                with open(self.config_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except Exception:
                pass
        return {
            'smtp_server':    'smtp.gmail.com',
            'smtp_port':      '587',
            'sender_email':   '',
            'sender_password':'',
            'email_subject':  '您的 薪資單',
            'email_body':     '{姓名} 您好：\n\n附件為公司的薪資條電子檔～請查收。\n\n請注意，公司個人薪資為保密資料，請勿洩露給任何人或討論，謝謝您的合作。\n \n\nSunny 敬上',
        }

    def _collect_settings(self):
        return {
            'smtp_server':    self.smtp_server_var.get(),
            'smtp_port':      self.smtp_port_var.get(),
            'sender_email':   self.sender_email_var.get(),
            'sender_password':self.sender_password_var.get(),
            'email_subject':  self.email_subject_var.get(),
            'email_body':     self.email_body_text.get('1.0', 'end-1c'),
        }

    def _write_settings(self):
        with open(self.config_file, 'w', encoding='utf-8') as f:
            json.dump(self._collect_settings(), f, ensure_ascii=False, indent=2)
        messagebox.showinfo("儲存成功", "郵件設定已儲存")

    def _export_settings(self):
        path = filedialog.asksaveasfilename(
            title="匯出郵件設定",
            defaultextension=".json",
            initialfile="郵件設定.json",
            filetypes=[("JSON 檔案", "*.json")])
        if not path:
            return
        try:
            with open(path, 'w', encoding='utf-8') as f:
                json.dump(self._collect_settings(), f, ensure_ascii=False, indent=2)
        except Exception as e:
            messagebox.showerror("匯出失敗", str(e))
            return
        messagebox.showinfo("匯出完成",
            f"郵件設定已匯出：\n{path}\n\n注意：檔案內含郵件密碼，請妥善保管。")

    def _import_settings(self):
        path = filedialog.askopenfilename(
            title="匯入郵件設定",
            filetypes=[("JSON 檔案", "*.json"), ("所有檔案", "*.*")])
        if not path:
            return
        try:
            with open(path, 'r', encoding='utf-8') as f:
                data = json.load(f)
            if not isinstance(data, dict):
                raise ValueError("設定檔結構不正確")
        except Exception as e:
            messagebox.showerror("匯入失敗", f"無法讀取設定檔：\n{e}")
            return
        self._apply_settings(data)
        with open(self.config_file, 'w', encoding='utf-8') as f:
            json.dump(self._collect_settings(), f, ensure_ascii=False, indent=2)
        messagebox.showinfo("匯入完成", "郵件設定已匯入並儲存")

    def _apply_settings(self, data):
        self.smtp_server_var.set(data.get('smtp_server', ''))
        self.smtp_port_var.set(data.get('smtp_port', ''))
        self.sender_email_var.set(data.get('sender_email', ''))
        self.sender_password_var.set(data.get('sender_password', ''))
        self.email_subject_var.set(data.get('email_subject', ''))
        self.email_body_text.delete('1.0', 'end')
        self.email_body_text.insert('1.0', data.get('email_body', ''))

    def _load_employees(self):
        if self.emp_file.exists():
            try:
                with open(self.emp_file, 'r', encoding='utf-8') as f:
                    return json.load(f).get('employees', [])
            except Exception:
                pass
        return []

    def _write_employees(self):
        with open(self.emp_file, 'w', encoding='utf-8') as f:
            json.dump({'employees': self.employees}, f, ensure_ascii=False, indent=2)

    # ── Main UI ───────────────────────────────────────────

    def _build_ui(self):
        self.nb = ttk.Notebook(self.root)
        self.nb.pack(fill='both', expand=True, padx=6, pady=6)

        frames = {
            'emp':      ttk.Frame(self.nb),
            'rename':   ttk.Frame(self.nb),
            'email':    ttk.Frame(self.nb),
            'settings': ttk.Frame(self.nb),
        }
        self.nb.add(frames['emp'],      text='  員工設定  ')
        self.nb.add(frames['rename'],   text='  批量重命名  ')
        self.nb.add(frames['email'],    text='  發送郵件  ')
        self.nb.add(frames['settings'], text='  郵件設定  ')

        self._build_employee_tab(frames['emp'])
        self._build_rename_tab(frames['rename'])
        self._build_email_tab(frames['email'])
        self._build_settings_tab(frames['settings'])

        self.status_var = tk.StringVar(value="就緒")
        tk.Label(self.root, textvariable=self.status_var,
                 bg='#ecf0f1', relief='sunken', anchor='w',
                 font=('Microsoft JhengHei', 9), padx=10).pack(fill='x', side='bottom')

    # ══════════════════════════════════════════════════════
    #  Tab 1：員工設定
    # ══════════════════════════════════════════════════════

    def _build_employee_tab(self, parent):
        main = ttk.Frame(parent, padding=10)
        main.pack(fill='both', expand=True)

        # Toolbar
        tb = ttk.Frame(main)
        tb.pack(fill='x', pady=(0, 6))
        for text, cmd in [
            ("新增員工",   self._emp_add),
            ("編輯",      self._emp_edit),
            ("刪除",      self._emp_delete),
        ]:
            ttk.Button(tb, text=text, command=cmd).pack(side='left', padx=3)

        ttk.Separator(tb, orient='vertical').pack(side='left', fill='y', padx=8, pady=2)

        for text, cmd in [
            ("從檔案匯入",     self._emp_import),
            ("下載 Excel 範本", self._emp_dl_template),
        ]:
            ttk.Button(tb, text=text, command=cmd).pack(side='left', padx=3)

        self.emp_count_var = tk.StringVar()
        ttk.Label(tb, textvariable=self.emp_count_var, foreground='gray').pack(side='right', padx=6)

        # Search bar
        sf = ttk.Frame(main)
        sf.pack(fill='x', pady=(0, 4))
        ttk.Label(sf, text="搜尋：").pack(side='left', padx=(0, 4))
        self.emp_search_var = tk.StringVar()
        self.emp_search_var.trace_add('write', lambda *_: self._emp_refresh())
        ttk.Entry(sf, textvariable=self.emp_search_var, width=30).pack(side='left')
        ttk.Button(sf, text="清除", width=5,
                   command=lambda: self.emp_search_var.set('')).pack(side='left', padx=4)
        ttk.Label(sf, text="（可搜尋編號、姓名、英文名、Email）",
                  foreground='gray').pack(side='left', padx=4)

        # Treeview
        tf = ttk.Frame(main)
        tf.pack(fill='both', expand=True)
        vsb = ttk.Scrollbar(tf)
        vsb.pack(side='right', fill='y')
        self.emp_tree = ttk.Treeview(
            tf, columns=('id', 'name', 'english_name', 'email'),
            show='headings', yscrollcommand=vsb.set)
        for col, heading, w, stretch in [
            ('id',           '員工編號', 100, False),
            ('name',         '姓名',    110, False),
            ('english_name', '英文名',  180, False),
            ('email',        'Email',   300, True),
        ]:
            self.emp_tree.heading(col, text=heading)
            self.emp_tree.column(col, width=w, stretch=stretch, anchor='w' if col == 'email' else 'center')
        self.emp_tree.pack(fill='both', expand=True)
        vsb.config(command=self.emp_tree.yview)
        self.emp_tree.bind('<Double-1>', lambda _: self._emp_edit())

        self._emp_refresh()

    def _emp_refresh(self):
        query = self.emp_search_var.get().strip().lower() if hasattr(self, 'emp_search_var') else ''
        for item in self.emp_tree.get_children():
            self.emp_tree.delete(item)
        shown = 0
        for i, emp in enumerate(self.employees):
            if query and not any(
                query in str(emp.get(f, '')).lower()
                for f in ('id', 'name', 'english_name', 'email')
            ):
                continue
            # 用原始 index 當 iid，讓 edit/delete 在篩選狀態下也能找到正確員工
            self.emp_tree.insert('', 'end', iid=str(i), values=(
                emp.get('id', ''),
                emp.get('name', ''),
                emp.get('english_name', ''),
                emp.get('email', ''),
            ))
            shown += 1
        total = len(self.employees)
        if query:
            self.emp_count_var.set(f"找到 {shown} 位（共 {total} 位）")
        else:
            self.emp_count_var.set(f"共 {total} 位員工")

    def _emp_add(self):
        dlg = EmployeeDialog(self.root, "新增員工")
        if dlg.result:
            self.employees.append(dlg.result)
            self._emp_refresh()
            self._write_employees()
            self.status_var.set(f"已新增並儲存：{dlg.result['name']}")

    def _emp_edit(self):
        sel = self.emp_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "請先選取要編輯的員工")
            return
        idx = int(sel[0])   # iid 即原始清單索引
        dlg = EmployeeDialog(self.root, "編輯員工", employee=self.employees[idx])
        if dlg.result:
            self.employees[idx] = dlg.result
            self._emp_refresh()
            self._write_employees()
            self.status_var.set(f"已更新並儲存：{dlg.result['name']}")

    def _emp_delete(self):
        sel = self.emp_tree.selection()
        if not sel:
            messagebox.showinfo("提示", "請先選取要刪除的員工")
            return
        idx = int(sel[0])   # iid 即原始清單索引
        emp = self.employees[idx]
        if messagebox.askyesno("確認刪除",
                f"確定要刪除 {emp.get('name','')}（{emp.get('id','')}）？"):
            self.employees.pop(idx)
            self._emp_refresh()
            self._write_employees()
            self.status_var.set(f"已刪除並儲存：{emp.get('name','')}")

    def _emp_import(self):
        path = filedialog.askopenfilename(
            title="選擇員工清單檔案",
            filetypes=[
                ("支援的檔案", "*.xlsx *.xls *.csv *.json"),
                ("Excel 檔案", "*.xlsx *.xls"),
                ("CSV 檔案", "*.csv"),
                ("JSON 檔案", "*.json"),
                ("所有檔案", "*.*"),
            ])
        if not path:
            return
        ext = Path(path).suffix.lower()
        try:
            if ext in ('.xlsx', '.xls'):
                if not self._check_excel():
                    return
                records = self._read_emp_excel(path)
            elif ext == '.csv':
                records = self._read_emp_csv(path)
            elif ext == '.json':
                records = self._read_emp_json(path)
            else:
                messagebox.showerror("匯入失敗", f"不支援的檔案格式：{ext}")
                return
        except Exception as e:
            messagebox.showerror("匯入失敗", f"無法讀取檔案：\n{e}")
            return

        existing_ids = {e.get('id', '') for e in self.employees}
        added = skipped = 0
        skipped_ids = []
        for rec in records:
            emp_id = str(rec.get('id', '')).strip()
            if not emp_id:
                continue
            if emp_id in existing_ids:
                skipped += 1
                skipped_ids.append(emp_id)
                continue
            self.employees.append({
                'id':           emp_id,
                'name':         str(rec.get('name', '')).strip(),
                'english_name': str(rec.get('english_name', '')).strip(),
                'email':        str(rec.get('email', '')).strip(),
            })
            existing_ids.add(emp_id)
            added += 1
        self._emp_refresh()
        if added > 0:
            self._write_employees()
        msg = f"已匯入 {added} 位員工"
        if skipped:
            msg += f"\n\n略過 {skipped} 筆重複的員工編號：\n{', '.join(skipped_ids)}"
        messagebox.showinfo("匯入完成", msg)

    def _read_emp_excel(self, path):
        wb = openpyxl.load_workbook(path, data_only=True)
        ws = wb.active
        out = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not row or not row[0]:
                continue
            out.append({
                'id':           row[0],
                'name':         row[1] if len(row) > 1 and row[1] else '',
                'english_name': row[2] if len(row) > 2 and row[2] else '',
                'email':        row[3] if len(row) > 3 and row[3] else '',
            })
        return out

    def _read_emp_csv(self, path):
        rows = None
        last_err = None
        for enc in ('utf-8-sig', 'utf-8', 'cp950'):
            try:
                with open(path, 'r', encoding=enc, newline='') as f:
                    rows = list(csv.reader(f))
                break
            except UnicodeDecodeError as e:
                last_err = e
        if rows is None:
            raise ValueError(f"無法解碼 CSV：{last_err}")
        out = []
        for row in rows[1:]:   # 跳過表頭
            if not row or not str(row[0]).strip():
                continue
            out.append({
                'id':           row[0],
                'name':         row[1] if len(row) > 1 else '',
                'english_name': row[2] if len(row) > 2 else '',
                'email':        row[3] if len(row) > 3 else '',
            })
        return out

    def _read_emp_json(self, path):
        with open(path, 'r', encoding='utf-8') as f:
            data = json.load(f)
        if isinstance(data, dict):
            data = data.get('employees', [])
        if not isinstance(data, list):
            raise ValueError("JSON 結構不正確，應為員工陣列或 {employees:[...]}")
        out = []
        for item in data:
            if isinstance(item, dict):
                out.append(item)
        return out

    def _emp_dl_template(self):
        if not self._check_excel():
            return
        path = filedialog.asksaveasfilename(
            title="儲存員工範本",
            defaultextension=".xlsx",
            initialfile="員工清單範本.xlsx",
            filetypes=[("Excel 檔案", "*.xlsx")])
        if not path:
            return
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "員工清單"
        hf = openpyxl.styles.PatternFill('solid', fgColor='2C3E50')
        hfont = openpyxl.styles.Font(bold=True, color='FFFFFF', name='Microsoft JhengHei')
        for c, h in enumerate(['員工編號', '姓名', '英文名', 'Email'], 1):
            cell = ws.cell(row=1, column=c, value=h)
            cell.fill, cell.font = hf, hfont
        for r, row in enumerate([
            ('E001', '王小明', 'John Wang',  'john.wang@company.com'),
            ('E002', '李大華', 'David Li',   'david.li@company.com'),
            ('E003', '陳美玲', 'Mary Chen',  'mary.chen@company.com'),
        ], 2):
            for c, v in enumerate(row, 1):
                ws.cell(row=r, column=c, value=v)
        for col, w in zip('ABCD', [12, 12, 20, 34]):
            ws.column_dimensions[col].width = w
        wb.save(path)
        messagebox.showinfo("完成", f"員工範本已儲存：\n{path}")

    # ══════════════════════════════════════════════════════
    #  Tab 2：批量重命名
    # ══════════════════════════════════════════════════════

    def _build_rename_tab(self, parent):
        main = ttk.Frame(parent, padding=10)
        main.pack(fill='both', expand=True)

        # ── 設定區 ──
        cfg = ttk.LabelFrame(main, text=" 設定 ", padding=10)
        cfg.pack(fill='x', pady=(0, 6))
        cfg.columnconfigure(1, weight=1)

        # 前綴文字
        ttk.Label(cfg, text="前綴文字：").grid(row=0, column=0, sticky='e', padx=4, pady=5)
        self.rename_prefix_var = tk.StringVar()
        ttk.Entry(cfg, textvariable=self.rename_prefix_var, width=28).grid(
            row=0, column=1, sticky='w', padx=4, pady=5)
        ttk.Label(cfg,
            text="例：薪資單_202404　→ 新檔名：薪資單_202404_E001_王小明.pdf",
            foreground='gray').grid(row=0, column=2, columnspan=2, sticky='w', padx=4)

        # 來源 / 輸出
        self.rename_src_var = tk.StringVar()
        self.rename_out_var = tk.StringVar()
        for r, (lbl, var) in enumerate([
            ("來源 PDF 資料夾：", self.rename_src_var),
            ("輸出資料夾：",     self.rename_out_var),
        ], 1):
            ttk.Label(cfg, text=lbl).grid(row=r, column=0, sticky='e', padx=4, pady=5)
            ttk.Entry(cfg, textvariable=var).grid(row=r, column=1, columnspan=2,
                                                  sticky='ew', padx=4, pady=5)
            ttk.Button(cfg, text="瀏覽", width=6,
                       command=lambda v=var: self._browse_folder(v)).grid(
                           row=r, column=3, padx=4, pady=5)

        ttk.Button(cfg, text="掃描並預覽", command=self._scan_rename).grid(
            row=3, column=0, columnspan=4, pady=8)

        # ── 預覽表格 ──
        pf = ttk.LabelFrame(main, text=" 重命名預覽 ", padding=5)
        pf.pack(fill='both', expand=True, pady=(0, 6))
        vsb = ttk.Scrollbar(pf)
        vsb.pack(side='right', fill='y')
        self.rename_tree = ttk.Treeview(
            pf,
            columns=('orig', 'emp_id', 'emp_name', 'new', 'status'),
            show='headings',
            yscrollcommand=vsb.set)
        for col, heading, width, anchor, stretch in [
            ('orig',     '原始檔名', 230, 'w',      True),
            ('emp_id',   '員工編號',  90, 'center', False),
            ('emp_name', '姓名',      90, 'center', False),
            ('new',      '新檔名',   290, 'w',      True),
            ('status',   '狀態',      80, 'center', False),
        ]:
            self.rename_tree.heading(col, text=heading)
            self.rename_tree.column(col, width=width, anchor=anchor, stretch=stretch)
        self.rename_tree.pack(fill='both', expand=True)
        vsb.config(command=self.rename_tree.yview)
        self.rename_tree.tag_configure('success',   foreground='#27ae60')
        self.rename_tree.tag_configure('error',     foreground='#e74c3c')
        self.rename_tree.tag_configure('unmatched', foreground='#e67e22')

        # ── 底部 ──
        bot = ttk.Frame(main)
        bot.pack(fill='x', pady=(0, 6))
        self.rename_progress = ttk.Progressbar(bot, mode='determinate')
        self.rename_progress.pack(side='left', fill='x', expand=True, padx=(0, 8))
        ttk.Button(bot, text="執行重命名", command=self._execute_rename).pack(side='right')

        lf = ttk.LabelFrame(main, text=" 執行記錄 ", padding=5)
        lf.pack(fill='x')
        self.rename_log = scrolledtext.ScrolledText(
            lf, height=5, font=('Consolas', 9), state='disabled')
        self.rename_log.pack(fill='x')
        self.rename_log.tag_configure('success', foreground='#27ae60')
        self.rename_log.tag_configure('error',   foreground='#e74c3c')
        self.rename_log.tag_configure('info',    foreground='#2980b9')

    # ── 員工匹配邏輯 ───────────────────────────────────────

    def _match_by_stem(self, stem):
        """
        比對原始 PDF 檔名（無副檔名）與員工清單。
        支援：
          1. 員工編號開頭                （E001.pdf）
          2. 員工編號 + 英文名開頭        （E001JohnWang.pdf）
          3. 員工編號 + 分隔符號開頭      （E001_xxx.pdf）
        """
        stem_up = stem.upper().replace(' ', '')
        for emp in self.employees:
            eid = emp.get('id', '').upper()
            if not eid:
                continue
            # 以員工編號開頭（含後接分隔或英文名）
            if stem_up.startswith(eid):
                return emp
            # 英文名折疊後比對
            eng = emp.get('english_name', '').upper().replace(' ', '')
            if eng and stem_up.startswith(eid + eng):
                return emp
        return None

    def _match_by_content(self, filename):
        """
        從已重命名的檔名（前綴_ID_姓名.pdf）反向找回員工，
        供發送郵件頁使用。
        """
        stem = Path(filename).stem
        # 優先：ID + 姓名同時出現
        for emp in self.employees:
            eid  = emp.get('id', '')
            name = emp.get('name', '')
            if eid and name and eid in stem and name in stem:
                return emp
        # 次要：只靠 ID
        for emp in self.employees:
            eid = emp.get('id', '')
            if eid and f'_{eid}_' in f'_{stem}_':
                return emp
        return None

    # ── 重命名操作 ─────────────────────────────────────────

    def _scan_rename(self):
        src    = self.rename_src_var.get()
        prefix = self.rename_prefix_var.get().strip()
        if not src:
            messagebox.showwarning("提示", "請選擇來源 PDF 資料夾")
            return
        if not prefix:
            messagebox.showwarning("提示", "請輸入前綴文字（例：薪資單_202404）")
            return
        if not self.employees:
            messagebox.showwarning("提示",
                "員工清單為空，請先到「員工設定」分頁新增員工")
            self.nb.select(0)
            return

        pdfs = sorted(Path(src).glob('*.[pP][dD][fF]'))
        for item in self.rename_tree.get_children():
            self.rename_tree.delete(item)

        matched = unmatched = 0
        for pdf in pdfs:
            emp = self._match_by_stem(pdf.stem)
            if emp:
                new_name = f"{prefix}_{emp['id']}_{emp['name']}.pdf"
                self.rename_tree.insert('', 'end',
                    values=(pdf.name, emp['id'], emp['name'], new_name, '待處理'))
                matched += 1
            else:
                self.rename_tree.insert('', 'end',
                    values=(pdf.name, '—', '—', '（未匹配）', '未匹配'),
                    tags=('unmatched',))
                unmatched += 1

        msg = (f"掃描完成：共 {len(pdfs)} 個 PDF，"
               f"匹配 {matched} 個，未匹配 {unmatched} 個")
        self.status_var.set(msg)
        if unmatched:
            messagebox.showwarning("部分未匹配",
                f"{msg}\n\n未匹配的檔案不會被重命名，\n請確認員工編號是否出現在原始檔名開頭。")
        else:
            messagebox.showinfo("掃描完成", msg)

    def _execute_rename(self):
        out   = self.rename_out_var.get()
        items = [i for i in self.rename_tree.get_children()
                 if str(self.rename_tree.item(i)['values'][4]) == '待處理']
        if not out:
            messagebox.showwarning("提示", "請選擇輸出資料夾")
            return
        if not items:
            messagebox.showwarning("提示", "沒有可處理的檔案（請先掃描）")
            return
        if not messagebox.askyesno("確認", f"確定要重命名 {len(items)} 個檔案？"):
            return
        threading.Thread(target=self._rename_worker, args=(items,), daemon=True).start()

    def _rename_worker(self, items):
        src = Path(self.rename_src_var.get())
        out = Path(self.rename_out_var.get())
        out.mkdir(parents=True, exist_ok=True)

        self.rename_progress['maximum'] = len(items)
        self.rename_progress['value']   = 0
        success = failed = 0
        self._log(self.rename_log, f"開始重命名，共 {len(items)} 個檔案...", 'info')
        self.status_var.set("重命名中...")

        for i, item in enumerate(items):
            vals     = self.rename_tree.item(item)['values']
            orig     = str(vals[0])
            new_name = str(vals[3])
            try:
                src_file = src / orig
                if not src_file.exists():
                    raise FileNotFoundError("找不到原始檔案")
                shutil.copy2(str(src_file), str(out / new_name))
                self.rename_tree.set(item, 'status', '成功')
                self.rename_tree.item(item, tags=('success',))
                self._log(self.rename_log, f"[OK]  {orig}  →  {new_name}", 'success')
                success += 1
            except Exception as e:
                self.rename_tree.set(item, 'status', '失敗')
                self.rename_tree.item(item, tags=('error',))
                self._log(self.rename_log, f"[NG]  {orig}  失敗：{e}", 'error')
                failed += 1
            self.rename_progress['value'] = i + 1
            self.root.update_idletasks()

        summary = f"重命名完成｜成功 {success}，失敗 {failed}"
        self._log(self.rename_log, summary, 'info')
        self.status_var.set(summary)
        messagebox.showinfo("完成", f"重命名完成！\n\n成功：{success} 個\n失敗：{failed} 個")

    # ══════════════════════════════════════════════════════
    #  Tab 3：發送郵件
    # ══════════════════════════════════════════════════════

    def _build_email_tab(self, parent):
        main = ttk.Frame(parent, padding=10)
        main.pack(fill='both', expand=True)

        cfg = ttk.LabelFrame(main, text=" 設定 ", padding=10)
        cfg.pack(fill='x', pady=(0, 6))
        cfg.columnconfigure(1, weight=1)

        self.email_pdf_var = tk.StringVar()
        ttk.Label(cfg, text="PDF 資料夾：").grid(row=0, column=0, sticky='e', padx=4, pady=5)
        ttk.Entry(cfg, textvariable=self.email_pdf_var).grid(
            row=0, column=1, sticky='ew', padx=4, pady=5)
        ttk.Button(cfg, text="瀏覽", width=6,
                   command=lambda: self._browse_folder(self.email_pdf_var)).grid(
                       row=0, column=2, padx=4)
        ttk.Button(cfg, text="使用重命名輸出資料夾",
                   command=self._sync_output).grid(row=0, column=3, padx=4)

        ttk.Button(cfg, text="掃描並預覽", command=self._scan_email).grid(
            row=1, column=0, columnspan=4, pady=8)

        # Preview
        pf = ttk.LabelFrame(main, text=" 發送清單預覽 ", padding=5)
        pf.pack(fill='both', expand=True, pady=(0, 6))
        vsb = ttk.Scrollbar(pf)
        vsb.pack(side='right', fill='y')
        self.email_tree = ttk.Treeview(
            pf, columns=('name', 'email', 'pdf', 'status'),
            show='headings', yscrollcommand=vsb.set)
        for col, heading, width, anchor, stretch in [
            ('name',   '收件人',  100, 'center', False),
            ('email',  'Email',   250, 'w',      True),
            ('pdf',    'PDF 檔名',280, 'w',      True),
            ('status', '狀態',     80, 'center', False),
        ]:
            self.email_tree.heading(col, text=heading)
            self.email_tree.column(col, width=width, anchor=anchor, stretch=stretch)
        self.email_tree.pack(fill='both', expand=True)
        vsb.config(command=self.email_tree.yview)
        self.email_tree.tag_configure('success',   foreground='#27ae60')
        self.email_tree.tag_configure('error',     foreground='#e74c3c')
        self.email_tree.tag_configure('unmatched', foreground='#e67e22')

        bot = ttk.Frame(main)
        bot.pack(fill='x', pady=(0, 6))
        self.email_progress = ttk.Progressbar(bot, mode='determinate')
        self.email_progress.pack(side='left', fill='x', expand=True, padx=(0, 8))
        ttk.Button(bot, text="開始發送郵件", command=self._execute_email).pack(side='right')

        lf = ttk.LabelFrame(main, text=" 執行記錄 ", padding=5)
        lf.pack(fill='x')
        self.email_log = scrolledtext.ScrolledText(
            lf, height=5, font=('Consolas', 9), state='disabled')
        self.email_log.pack(fill='x')
        self.email_log.tag_configure('success', foreground='#27ae60')
        self.email_log.tag_configure('error',   foreground='#e74c3c')
        self.email_log.tag_configure('info',    foreground='#2980b9')

    def _sync_output(self):
        v = self.rename_out_var.get()
        if v:
            self.email_pdf_var.set(v)
        else:
            messagebox.showinfo("提示", "請先在「批量重命名」設定輸出資料夾")

    def _scan_email(self):
        pdf_dir = self.email_pdf_var.get()
        if not pdf_dir:
            messagebox.showwarning("提示", "請選擇 PDF 資料夾")
            return
        if not self.employees:
            messagebox.showwarning("提示",
                "員工清單為空，請先到「員工設定」分頁新增員工")
            self.nb.select(0)
            return

        pdfs = sorted(Path(pdf_dir).glob('*.[pP][dD][fF]'))
        for item in self.email_tree.get_children():
            self.email_tree.delete(item)

        matched = unmatched = 0
        for pdf in pdfs:
            emp = self._match_by_content(pdf.name)
            if emp:
                addr   = emp.get('email', '')
                status = '待發送' if addr else '無 Email'
                self.email_tree.insert('', 'end',
                    values=(emp['name'], addr, pdf.name, status))
                matched += 1
            else:
                self.email_tree.insert('', 'end',
                    values=('（未匹配）', '—', pdf.name, '未匹配'),
                    tags=('unmatched',))
                unmatched += 1

        msg = (f"掃描完成：共 {len(pdfs)} 個 PDF，"
               f"匹配 {matched}，未匹配 {unmatched}")
        self.status_var.set(msg)
        if unmatched:
            messagebox.showwarning("部分未匹配", f"{msg}\n\n未匹配的檔案不會被發送。")
        else:
            messagebox.showinfo("掃描完成", msg)

    def _execute_email(self):
        if not self.sender_email_var.get() or not self.sender_password_var.get():
            messagebox.showwarning("提示", "請先到「郵件設定」填寫帳號和密碼")
            self.nb.select(3)
            return
        pdf_dir  = self.email_pdf_var.get()
        sendable = [i for i in self.email_tree.get_children()
                    if str(self.email_tree.item(i)['values'][3]) == '待發送']
        if not pdf_dir:
            messagebox.showwarning("提示", "請選擇 PDF 資料夾")
            return
        if not sendable:
            messagebox.showwarning("提示",
                "沒有可發送的郵件，請先掃描並確認清單")
            return
        if not messagebox.askyesno("確認",
                f"確定要發送郵件給 {len(sendable)} 位收件人？\n此操作無法撤回。"):
            return
        threading.Thread(target=self._email_worker,
                         args=(pdf_dir, sendable), daemon=True).start()

    def _email_worker(self, pdf_folder, items):
        smtp_server  = self.smtp_server_var.get()
        smtp_port_s  = self.smtp_port_var.get()
        sender       = self.sender_email_var.get()
        password     = self.sender_password_var.get()
        subj_tmpl    = self.email_subject_var.get()
        body_tmpl    = self.email_body_text.get('1.0', 'end-1c')
        pdf_dir      = Path(pdf_folder)
        now          = datetime.now()

        total   = len(items)
        success = failed = 0
        self.email_progress['maximum'] = total
        self.email_progress['value']   = 0
        self._log(self.email_log, f"連接 {smtp_server}:{smtp_port_s}...", 'info')
        self.status_var.set("連接郵件伺服器...")

        try:
            port = int(smtp_port_s)
            ctx  = ssl.create_default_context()
            if port == 465:
                srv = smtplib.SMTP_SSL(smtp_server, port, context=ctx)
            else:
                srv = smtplib.SMTP(smtp_server, port)
                srv.ehlo()
                srv.starttls(context=ctx)
            srv.login(sender, password)
        except Exception as e:
            self._log(self.email_log, f"SMTP 連線失敗：{e}", 'error')
            self.status_var.set("SMTP 連線失敗")
            messagebox.showerror("連線失敗", f"無法連接郵件伺服器：\n{e}")
            return

        self._log(self.email_log, "SMTP 連線成功", 'success')
        try:
            for i, item in enumerate(items):
                vals     = self.email_tree.item(item)['values']
                name, email_addr, pdf_name = str(vals[0]), str(vals[1]), str(vals[2])
                try:
                    pdf_file = pdf_dir / pdf_name
                    if not pdf_file.exists():
                        raise FileNotFoundError(f"找不到 {pdf_name}")

                    subject = (subj_tmpl
                               .replace('{姓名}',  name)
                               .replace('{year}',  str(now.year))
                               .replace('{month}', str(now.month).zfill(2)))
                    body = body_tmpl.replace('{姓名}', name)

                    msg = MIMEMultipart()
                    msg['From']    = sender
                    msg['To']      = email_addr
                    msg['Subject'] = subject
                    msg.attach(MIMEText(body, 'plain', 'utf-8'))

                    with open(pdf_file, 'rb') as f:
                        part = MIMEBase('application', 'octet-stream')
                        part.set_payload(f.read())
                    encoders.encode_base64(part)
                    part.add_header('Content-Disposition', 'attachment',
                                    filename=('utf-8', '', pdf_name))
                    msg.attach(part)

                    srv.sendmail(sender, email_addr, msg.as_string())
                    self.email_tree.set(item, 'status', '已發送')
                    self.email_tree.item(item, tags=('success',))
                    self._log(self.email_log, f"[OK]  {name} <{email_addr}>", 'success')
                    success += 1
                except Exception as e:
                    self.email_tree.set(item, 'status', '失敗')
                    self.email_tree.item(item, tags=('error',))
                    self._log(self.email_log, f"[NG]  {name} <{email_addr}> 失敗：{e}", 'error')
                    failed += 1

                self.email_progress['value'] = i + 1
                self.root.update_idletasks()
        finally:
            try:
                srv.quit()
            except Exception:
                pass

        summary = f"郵件發送完成｜成功 {success}，失敗 {failed}"
        self._log(self.email_log, summary, 'info')
        self.status_var.set(summary)
        messagebox.showinfo("完成", f"郵件發送完成！\n\n成功：{success} 封\n失敗：{failed} 封")

    # ══════════════════════════════════════════════════════
    #  Tab 4：郵件設定
    # ══════════════════════════════════════════════════════

    def _build_settings_tab(self, parent):
        main = ttk.Frame(parent, padding=20)
        main.pack(fill='both', expand=True)

        # 設定檔匯出 / 匯入
        bf2 = ttk.Frame(main)
        bf2.pack(anchor='w', pady=(0, 10))
        ttk.Label(bf2, text="設定檔轉移：").pack(side='left', padx=(0, 2))
        ttk.Button(bf2, text="匯出設定", command=self._export_settings).pack(side='left', padx=6)
        ttk.Button(bf2, text="匯入設定", command=self._import_settings).pack(side='left', padx=6)

        # SMTP
        sf = ttk.LabelFrame(main, text=" SMTP 郵件伺服器設定 ", padding=15)
        sf.pack(fill='x', pady=(0, 12))
        sf.columnconfigure(1, weight=1)

        self.smtp_server_var    = tk.StringVar(value=self.settings.get('smtp_server',    ''))
        self.smtp_port_var      = tk.StringVar(value=self.settings.get('smtp_port',      ''))
        self.sender_email_var   = tk.StringVar(value=self.settings.get('sender_email',   ''))
        self.sender_password_var= tk.StringVar(value=self.settings.get('sender_password',''))

        for i, (lbl, var, pwd, hint) in enumerate([
            ("SMTP 伺服器：", self.smtp_server_var,     False, "例：smtp.gmail.com"),
            ("SMTP 埠：",    self.smtp_port_var,        False, "587 (TLS) 或 465 (SSL)"),
            ("寄件者 Email：",self.sender_email_var,    False, ""),
            ("郵件密碼：",   self.sender_password_var,  True,  "Gmail 請使用「應用程式密碼」"),
        ]):
            ttk.Label(sf, text=lbl).grid(row=i, column=0, sticky='e', padx=6, pady=5)
            ttk.Entry(sf, textvariable=var, show='*' if pwd else '', width=38).grid(
                row=i, column=1, sticky='ew', padx=6, pady=5)
            if hint:
                ttk.Label(sf, text=hint, foreground='gray').grid(
                    row=i, column=2, sticky='w', padx=4)

        # Email template
        tf = ttk.LabelFrame(main, text=" 郵件範本 ", padding=15)
        tf.pack(fill='x', pady=(0, 12))
        tf.columnconfigure(1, weight=1)

        self.email_subject_var = tk.StringVar(value=self.settings.get('email_subject', ''))
        ttk.Label(tf, text="郵件主旨：").grid(row=0, column=0, sticky='e', padx=6, pady=5)
        ttk.Entry(tf, textvariable=self.email_subject_var, width=50).grid(
            row=0, column=1, sticky='ew', padx=6, pady=5)
        ttk.Label(tf, text="可用 {姓名} {year} {month}", foreground='gray').grid(
            row=0, column=2, sticky='w', padx=4)

        ttk.Label(tf, text="郵件內容：").grid(row=1, column=0, sticky='ne', padx=6, pady=5)
        self.email_body_text = scrolledtext.ScrolledText(
            tf, width=50, height=7, font=('Microsoft JhengHei', 10))
        self.email_body_text.grid(row=1, column=1, sticky='ew', padx=6, pady=5)
        self.email_body_text.insert('1.0', self.settings.get('email_body', ''))
        ttk.Label(tf, text="可用 {姓名}", foreground='gray').grid(
            row=1, column=2, sticky='nw', padx=4)

        # Gmail hint
        hf = ttk.LabelFrame(main, text=" Gmail 設定說明 ", padding=10)
        hf.pack(fill='x', pady=(0, 12))
        ttk.Label(hf, justify='left', foreground='#555', text=(
            "若使用 Gmail：\n"
            "1. 前往 Google 帳戶 → 安全性 → 開啟兩步驟驗證\n"
            "2. 搜尋「應用程式密碼」，建立一組 16 碼密碼\n"
            "3. 將該密碼填入上方「郵件密碼」（非 Google 帳號密碼）\n"
            "4. SMTP 伺服器：smtp.gmail.com　埠：587"
        )).pack(anchor='w')

        bf = ttk.Frame(main)
        bf.pack(pady=6)
        ttk.Button(bf, text="測試 SMTP 連線", command=self._test_smtp).pack(side='left', padx=6)
        ttk.Button(bf, text="儲存設定",       command=self._write_settings).pack(side='left', padx=6)

    # ── SMTP test ──────────────────────────────────────────

    def _test_smtp(self):
        server = self.smtp_server_var.get()
        port_s = self.smtp_port_var.get()
        email  = self.sender_email_var.get()
        pw     = self.sender_password_var.get()
        if not all([server, port_s, email, pw]):
            messagebox.showwarning("提示", "請填寫所有 SMTP 設定欄位")
            return
        def worker():
            try:
                port = int(port_s)
                ctx  = ssl.create_default_context()
                if port == 465:
                    with smtplib.SMTP_SSL(server, port, context=ctx) as s:
                        s.login(email, pw)
                else:
                    with smtplib.SMTP(server, port) as s:
                        s.ehlo()
                        s.starttls(context=ctx)
                        s.login(email, pw)
                messagebox.showinfo("連線成功", "SMTP 連線測試成功！\n設定正確，可以正常發送郵件。")
            except Exception as e:
                messagebox.showerror("連線失敗", f"SMTP 連線失敗：\n{e}")
        threading.Thread(target=worker, daemon=True).start()

    # ── 共用工具 ───────────────────────────────────────────

    def _browse_folder(self, var):
        path = filedialog.askdirectory(title="選擇資料夾")
        if path:
            var.set(path)

    def _check_excel(self):
        if not EXCEL_AVAILABLE:
            messagebox.showerror("缺少套件",
                "找不到 openpyxl，請執行：\n\npip install openpyxl")
            return False
        return True

    def _log(self, widget, message, tag=''):
        ts = datetime.now().strftime('%H:%M:%S')
        widget.config(state='normal')
        widget.insert('end', f"[{ts}] {message}\n", tag)
        widget.see('end')
        widget.config(state='disabled')

    def run(self):
        self.root.mainloop()


if __name__ == '__main__':
    app = PDFSalaryTool()
    app.run()
