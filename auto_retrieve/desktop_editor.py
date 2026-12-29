"""离线工作簿编辑器。分页显示，保存时检查所打开的文件版本。"""
import os
import tempfile
import tkinter as tk
from tkinter import ttk, messagebox
from openpyxl.utils import get_column_letter
from .workflow import sha


def save_workbook(book, path, expected):
    if sha(path) != expected:
        raise ValueError("文件已被其他程序修改。请关闭编辑器并重新打开最新版本。")
    fd, temp = tempfile.mkstemp(dir=path.parent, suffix=".xlsx", prefix="~编辑_")
    os.close(fd)
    try:
        book.save(temp)
        if sha(path) != expected:
            raise ValueError("保存期间文件已被修改，请重新打开。")
        os.replace(temp, path)
    finally:
        if os.path.exists(temp):
            os.unlink(temp)
    return sha(path)


class Editor:
    PAGE = 80

    def __init__(self, app, book, path, digest):
        self.app, self.book, self.path, self.digest = app, book, path, digest
        self.win = tk.Toplevel(app.root)
        self.win.title("工作簿编辑 · " + path.name)
        self.win.geometry("1080x660")
        self.win.minsize(720, 450)
        self.win.transient(app.root)
        self.win.grab_set()
        self.dirty = False
        self.saving = False
        self.sheet = tk.StringVar(value=book.sheetnames[0])
        self.query = tk.StringVar()
        self.page = 0
        title = ttk.Frame(self.win, padding=(20, 16, 20, 8))
        title.pack(fill="x")
        ttk.Label(title, text=path.stem, style="Title.TLabel").pack(side="left")
        self.save_btn = ttk.Button(title, text="保存修改", style="Primary.TButton", command=self.save)
        self.save_btn.pack(side="right")
        bar = ttk.Frame(self.win, padding=(20, 2, 20, 10))
        bar.pack(fill="x")
        combo = ttk.Combobox(bar, textvariable=self.sheet, values=book.sheetnames, state="readonly", width=23)
        combo.pack(side="left")
        combo.bind("<<ComboboxSelected>>", lambda e: self.filter())
        ent = ttk.Entry(bar, textvariable=self.query, width=25)
        ent.pack(side="left", padx=(12,4))
        ent.bind("<Return>", lambda e:self.filter())
        ttk.Button(bar, text="搜索本表", command=self.filter).pack(side="left")
        ttk.Button(bar, text="清除", command=self.reset).pack(side="left", padx=4)
        area = ttk.Frame(self.win)
        area.pack(fill="both", expand=True, padx=20)
        area.rowconfigure(0, weight=1)
        area.columnconfigure(0, weight=1)
        self.grid = ttk.Treeview(area, show="headings")
        self.grid.grid(row=0, column=0, sticky="nsew")
        for orient, r, c in (("vertical",0,1),("horizontal",1,0)):
            vertical = orient == "vertical"
            sb = ttk.Scrollbar(area, orient=orient, command=self.grid.yview if vertical else self.grid.xview)
            self.grid.configure(**{("yscrollcommand" if vertical else "xscrollcommand"):sb.set})
            sb.grid(row=r, column=c, sticky="ns" if vertical else "ew")
        self.grid.bind("<Double-1>", self.edit)
        foot = ttk.Frame(self.win, padding=(20,10))
        foot.pack(fill="x")
        self.caption = ttk.Label(foot)
        self.caption.pack(side="left")
        for text, delta in (("下一页",1),("上一页",-1)):
            ttk.Button(foot,text=text,command=lambda d=delta:self.turn(d)).pack(side="right",padx=3)
        self.win.protocol("WM_DELETE_WINDOW", self.close)
        self.win.bind("<Control-s>",lambda e:self.save())
        self.filter()

    def reset(self):
        self.query.set("")
        self.filter()

    def filter(self):
        self.ws = self.book[self.sheet.get()]
        q = self.query.get().strip().casefold()
        self.rows = [i for i, row in enumerate(self.ws.values, 1) if i > 1 and
                     any(q in str(x).casefold() for x in row if x is not None)] if q else range(2, self.ws.max_row+1)
        self.page = 0
        self.cols = [str(c.value or get_column_letter(c.column)) for c in self.ws[1]]
        keys = [str(i) for i in range(len(self.cols))]
        self.grid.configure(columns=keys)
        for k, col in zip(keys,self.cols):
            self.grid.heading(k, text=col)
            self.grid.column(k, width=300 if col in ("题名","本步建议依据","含义","说明") else 145, stretch=False)
        self.show()

    def turn(self, delta):
        self.page = max(0,min(self.page+delta, max(0,(len(self.rows)-1)//self.PAGE)))
        self.show()

    def show(self):
        self.grid.delete(*self.grid.get_children())
        for r in self.rows[self.page*self.PAGE:(self.page+1)*self.PAGE]:
            self.grid.insert("", "end", iid=str(r), values=["" if c.value is None else str(c.value) for c in (self.ws.cell(r,i) for i in range(1,len(self.cols)+1))])
        self.caption.config(text=f"{len(self.rows):,} 行   ·   第 {self.page+1} / {max(1,(len(self.rows)+self.PAGE-1)//self.PAGE)} 页   ·   双击单元格编辑" + ("   ·   有未保存修改" if self.dirty else ""))

    def edit(self, e):
        row = self.grid.identify_row(e.y)
        col = self.grid.identify_column(e.x)
        if self.saving or not row or not col or self.grid.identify_region(e.x,e.y) != "cell":
            return
        idx = int(col[1:])-1
        if self.cols[idx] == "记录ID":
            messagebox.showinfo("记录编号","记录 ID 用于关联各步。请通过审核决定保留或剔除论文。",parent=self.win)
            return
        cell = self.ws.cell(int(row),idx+1)
        dialog = tk.Toplevel(self.win)
        dialog.title("编辑 · " + self.cols[idx])
        dialog.transient(self.win)
        dialog.grab_set()
        pane = ttk.Frame(dialog,padding=18)
        pane.pack(fill="both",expand=True)
        ttk.Label(pane,text=f"{self.cols[idx]}    {cell.coordinate}",style="Section.TLabel").pack(anchor="w",pady=(0,8))
        decision = self.cols[idx]=="审核决定"
        if decision:
            field = ttk.Combobox(pane,values=("保留","剔除"),state="readonly")
            field.set(str(cell.value or "保留"))
        else:
            field = tk.Text(pane,height=5,width=53,font=("Microsoft YaHei UI",10),wrap="word",relief="solid",bd=1)
            field.insert("1.0","" if cell.value is None else str(cell.value))
        field.pack(fill="both",expand=True)
        field.focus_set()
        def dismiss():
            dialog.destroy()
            self.win.grab_set()
        def take():
            value = field.get() if decision else field.get("1.0","end-1c")
            if cell.data_type == "n" and cell.value is not None and value:
                try:
                    value = float(value) if "." in value else int(value)
                except ValueError:
                    pass
            cell.value = value or (0 if value == 0 else None)
            if isinstance(value,str) and value.startswith("="):
                cell.data_type = "s"
            self.dirty = True
            dismiss()
            self.show()
        ttk.Button(pane,text="应用修改",style="Primary.TButton",command=take).pack(anchor="e",pady=(10,0))
        dialog.protocol("WM_DELETE_WINDOW",dismiss)
        dialog.bind("<Escape>",lambda e:dismiss())

    def save(self):
        if self.saving or not self.dirty:
            return
        self.saving = True
        self.save_btn.state(["disabled"])
        def done(digest):
            self.digest, self.dirty = digest, False
            self.show()
        def finally_():
            self.saving=False
            self.save_btn.state(["!disabled"])
        self.app.job("正在保存工作簿",lambda:save_workbook(self.book,self.path,self.digest),done,finally_)
        
    def close(self):
        if self.saving:
            return
        if self.dirty and not messagebox.askyesno("关闭编辑器","仍有未保存的修改。放弃修改并关闭？",parent=self.win):
            return
        self.book.close()
        self.win.destroy()
        self.app.reload()
