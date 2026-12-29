"""论文核验工作台。全部计算与文件读写均在本机执行。"""
import getpass
import os
import queue
import threading
from dataclasses import replace
from datetime import date
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from openpyxl import load_workbook

from .config import load_config
from .desktop_editor import Editor
from . import desktop_intake as intake
from .workflow import (STEPS, IDS, NAMES, LABELS, STATE, SHEET, active_steps, approve,
                       create_run, execute, locked, refresh, set_target, sha)

PAPER, NAVY, TEAL, INK, MUTED = "#f1f5f4", "#173639", "#08786c", "#193537", "#526c6c"
FONT = "Microsoft YaHei UI"
LABEL = {k:f"{k}   {v}" for k,v in STEPS}
HINT = dict(zip(IDS, [
    "核对各库导入数量、题名和原始出处。", "核对第一署名单位，在审核决定中恢复或剔除记录。",
    "核对统计窗口、日期精度与补充时间。", "对照 SCI 与 EI 的 DOI、题名和年份。",
    "检查跨检索系统的重复项及保留记录。", "核对中文与外文记录的 DOI 和重复项。",
    "确认去重总量，再开始标注。", "核对作者中文名、拼音和所属学院。",
    "核对期刊分区、TOP 与学科。", "检查定级字段和判断依据。",
    "核对各统计工作表。直接修改的数值保存在本版交付稿中。"]))
EXCEL = [("Excel 工作簿", "*.xlsx *.xls")]


def read_state(folder):
    with locked(folder) as (folder,state):
        refresh(folder,state)
        return state


def open_book(path):
    before = sha(path)
    book = load_workbook(path)
    if sha(path) != before:
        book.close()
        raise ValueError("读取期间文件发生变动，请重新打开。")
    return book,before


def configure(root):
    root.configure(bg=PAPER)
    root.option_add("*Listbox.font", (FONT,10))
    style = ttk.Style(root)
    style.theme_use("clam")
    style.configure(".",font=(FONT,10),foreground=INK,background=PAPER)
    style.configure("TFrame",background=PAPER)
    style.configure("Card.TFrame",background="white")
    style.configure("TLabel",background=PAPER)
    style.configure("Title.TLabel",font=(FONT,19,"bold"))
    style.configure("Section.TLabel",font=(FONT,11,"bold"),background="white")
    style.configure("Muted.TLabel",foreground=MUTED,background="white")
    style.configure("Card.TLabel",background="white")
    style.configure("Tag.TLabel",background="#d9eee8",foreground="#086459",padding=(9,4))
    style.configure("TButton",padding=(10,6),background="#e4eeeb",borderwidth=0)
    style.map("TButton",background=[("active","#cfe2dc")])
    style.configure("Primary.TButton",background=TEAL,foreground="white",font=(FONT,10,"bold"),padding=(14,7))
    style.map("Primary.TButton",background=[("disabled","#aec7c2"),("active","#086358")])
    style.configure("Treeview",background="white",fieldbackground="white",rowheight=29,borderwidth=0)
    style.configure("Treeview.Heading",background="#e2eae7",font=(FONT,9,"bold"),padding=5)
    style.map("Treeview",background=[("selected","#c8e6de")],foreground=[("selected",INK)])
    style.configure("TEntry",fieldbackground="white",padding=5)
    style.configure("TCombobox",padding=3)


class App:
    def __init__(self, root, cfg):
        self.root,self.cfg=root,cfg
        self.folder=None
        self.state=None
        self.key="01"
        self.scans,self.options,self.blockers={},{},{}
        self.inputs={}
        self.dest={}
        self.busy=False
        self.messages=queue.Queue()
        self.root.title("论文核验工作台")
        root.iconbitmap(default=str(Path(__file__).parent/"assets"/"workbench.ico"))
        self.root.geometry(f"{min(1190,root.winfo_screenwidth()-30)}x{min(800,root.winfo_screenheight()-82)}")
        self.root.minsize(min(810,root.winfo_screenwidth()-20),min(575,root.winfo_screenheight()-70))
        self.status=tk.StringVar(value="请选择已有任务，或从任一步骤新建。")
        self.root.protocol("WM_DELETE_WINDOW", self.close)
        self.root.after(80,self.poll)
        top = tk.Frame(root,bg=NAVY,padx=22,pady=12)
        top.pack(fill="x")
        logo=tk.Canvas(top,width=34,height=32,background=NAVY,highlightthickness=0)
        logo.pack(side="left",padx=(0,8))
        logo.create_polygon(1,4,14,7,16,9,16,28,12,25,1,23,fill="#eff9f3",outline="")
        logo.create_polygon(18,9,21,7,33,4,33,23,21,25,18,28,fill="#83d2bb",outline="")
        tk.Label(top,text="论文核验工作台",font=(FONT,16,"bold"),bg=NAVY,fg="white").pack(side="left")
        tk.Label(top,text="本地工作区",font=(FONT,9),bg=NAVY,fg="#add6cd").pack(side="left",padx=14)
        for title,fn in [("新建任务",self.new),("打开任务",self.open)]:
            ttk.Button(top,text=title,command=fn).pack(side="right",padx=4)
        footer=ttk.Frame(root,padding=(18,8))
        footer.pack(side="bottom",fill="x")
        self.progress=ttk.Progressbar(footer,mode="indeterminate",length=100)
        self.progress.pack(side="right")
        ttk.Label(footer,textvariable=self.status,foreground=MUTED).pack(side="left")
        layout = ttk.Frame(root,padding=(16,14,16,0))
        layout.pack(fill="both",expand=True)
        rail=ttk.Frame(layout,style="Card.TFrame",padding=(9,12))
        rail.pack(side="left",fill="y",padx=(0,15))
        ttk.Label(rail,text="工作步骤",style="Section.TLabel").pack(anchor="w",padx=6,pady=(0,7))
        self.nav=ttk.Treeview(rail,columns=("step","state"),show="tree",selectmode="browse",displaycolumns=())
        self.nav.column("#0",width=193,minwidth=153,stretch=True)
        self.nav.pack(fill="both",expand=True)
        self.nav.tag_configure("off",foreground="#879995")
        self.nav.tag_configure("ok",foreground=TEAL)
        self.nav.tag_configure("alert",foreground="#9b581e")
        for key,title in STEPS:
            self.nav.insert("","end",iid=key,text=LABEL[key])
        self.nav.bind("<<TreeviewSelect>>",self.select)
        content=ttk.Frame(layout)
        content.pack(fill="both",expand=True)
        self.canvas=tk.Canvas(content,bg=PAPER,highlightthickness=0)
        scroll=ttk.Scrollbar(content,orient="vertical",command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=scroll.set)
        scroll.pack(side="right",fill="y")
        self.canvas.pack(side="left",fill="both",expand=True)
        self.main=ttk.Frame(self.canvas)
        window=self.canvas.create_window((0,0),window=self.main,anchor="nw")
        self.canvas.bind("<Configure>",lambda e:self.canvas.itemconfigure(window,width=e.width))
        self.main.bind("<Configure>",lambda e:self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        def wheel(e):
            if e.widget.winfo_toplevel()==root and self.canvas.yview()!=(0.0,1.0):
                self.canvas.yview_scroll(-int(e.delta/120),"units")
        root.bind("<MouseWheel>",wheel,add="+")
        self.nav.selection_set(self.key)
        self.draw()

    def close(self):
        if self.busy:
            messagebox.showinfo("正在处理","请等待当前文件操作完成后关闭。",parent=self.root)
        else:
            self.root.destroy()

    def job(self, text, work, done, cleanup=None):
        if self.busy:
            return
        self.busy=True
        self.job_name=text
        self.status.set(text+"…")
        self.progress.start(12)
        def worker():
            try:
                result=work()
                self.messages.put((done,result,None,cleanup))
            except Exception as exc:
                self.messages.put((done,None,exc,cleanup))
        threading.Thread(target=worker,daemon=True).start()

    def poll(self):
        try:
            done,result,error,cleanup=self.messages.get_nowait()
        except queue.Empty:
            pass
        else:
            self.busy=False
            self.progress.stop()
            try:
                if error is None:
                    self.status.set("就绪")
                    done(result)
                else:
                    self.status.set("操作未完成，可修正后重试。")
                    if isinstance(error,PermissionError):
                        message="文件被占用或目录不可写。请保存并关闭 Excel，或选择可写的输出位置后重试。"
                    elif isinstance(error,FileNotFoundError):
                        message="所选文件已经移动或删除，请重新选择输入文件或恢复原文件。"
                    elif isinstance(error,(ValueError,OSError)):
                        message=str(error)
                    else:
                        message="无法完成本次操作。请核对表格格式、工作表和所需字段，然后重新选择文件。"
                        import logging
                        logging.getLogger(__name__).error("工作台操作失败",exc_info=(type(error),error,error.__traceback__))
                    if self.folder and self.job_name!="正在读取任务与版本" and not cleanup:
                        self.blockers[self.key]=message
                        self.draw()
                    else:
                        messagebox.showinfo("需要处理",message,parent=self.root)
            finally:
                if cleanup:
                    cleanup()
        self.root.after(80,self.poll)

    def open(self):
        if self.busy:return
        path=filedialog.askdirectory(title="选择含有 流程状态.json 的任务目录",initialdir=self.cfg.output_dir if self.cfg.output_dir.is_dir() else None)
        if path:
            folder=Path(path)
            if not (folder/STATE).is_file():
                if messagebox.askyesno("尚未建立任务","这个文件夹还没有核验任务。要使用这里的 Excel 建立新任务吗？",parent=self.root):
                    self.new(folder)
                return
            self.load(folder)

    def load(self,folder):
        def done(state):
            self.folder,self.state=folder,state
            self.inputs,self.dest={},{ }
            self.scans,self.options,self.blockers={},{},{}
            steps=active_steps(state)
            self.key=next((k for k in steps if state["steps"][k]["status"]!="approved"),steps[-1])
            self.nav.selection_set(self.key)
            self.redraw()
            if state.get("portable") and self.key==steps[0] and state["steps"][self.key]["status"]=="pending":
                intake.scan(self)
        self.job("正在读取任务与版本",lambda:read_state(folder),done)

    def reload(self):
        if self.folder and not self.busy:
            def done(state):
                self.state=state
                self.redraw()
            self.job("正在核对文件版本",lambda:read_state(self.folder),done)

    def new(self,folder=None):
        if self.busy:return
        w=tk.Toplevel(self.root)
        w.title("新建核验任务")
        w.resizable(True,False)
        w.transient(self.root)
        w.grab_set()
        p=ttk.Frame(w,padding=20)
        p.pack(fill="both",expand=True)
        p.columnconfigure(1,weight=1)
        ttk.Label(p,text="新建核验任务",style="Title.TLabel").grid(row=0,column=0,columnspan=3,sticky="w",pady=(0,14))
        start=tk.StringVar(value=LABEL[self.key])
        target=tk.StringVar(value=LABEL["07"])
        for i,(text,var) in enumerate([("起始步骤",start),("结束步骤",target)],1):
            ttk.Label(p,text=text).grid(row=i,column=0,sticky="w")
            ttk.Combobox(p,state="readonly",values=list(LABEL.values()),textvariable=var,width=33).grid(row=i,column=1,columnspan=2,sticky="ew",pady=3)
        project=tk.StringVar(value=str(folder) if folder else "")
        ttk.Label(p,text="工程文件夹").grid(row=3,column=0,sticky="w",padx=(0,8))
        ttk.Entry(p,textvariable=project,width=42).grid(row=3,column=1,sticky="ew",pady=4)
        def choose_folder():
            folder=filedialog.askdirectory(parent=w,title="选择工程文件夹（可新建）",mustexist=False)
            if folder:project.set(folder)
        ttk.Button(p,text="选择文件夹",command=choose_folder).grid(row=3,column=2,padx=(6,0))
        ttk.Label(p,text="将 Excel 放在该文件夹第一层，文件名可自定。",foreground=MUTED).grid(row=4,column=1,columnspan=2,sticky="w")
        ttk.Label(p,text="核验参照").grid(row=5,column=0,sticky="w",pady=8)
        ttk.Label(p,text="内置人员名单及 5 份定级参照",style="Tag.TLabel").grid(row=5,column=1,columnspan=2,sticky="w")
        ttk.Button(p,text="输入文件与命名说明",command=lambda:messagebox.showinfo("输入文件与命名",intake.GUIDE,parent=w)).grid(row=6,column=1,sticky="w",pady=(0,8))
        dates=[]
        for r,(title,value) in enumerate([("统计开始日期",self.cfg.window_start),("统计结束日期",self.cfg.window_end)],8):
            var=tk.StringVar(value=value.isoformat())
            dates.append(var)
            ttk.Label(p,text=title).grid(row=r,column=0,sticky="w")
            ttk.Entry(p,textvariable=var).grid(row=r,column=1,sticky="ew",pady=3)
        strict=tk.BooleanVar(value=self.cfg.strict_first_affil)
        keep=tk.BooleanVar(value=self.cfg.keep_imprecise_dates)
        ttk.Checkbutton(p,text="要求第一署名单位为本校",variable=strict).grid(row=10,column=1,sticky="w")
        ttk.Checkbutton(p,text="保留日期精度不足的记录供核验",variable=keep).grid(row=11,column=1,sticky="w")
        def go():
            try:
                if not project.get().strip():
                    form_error.set("请选择一个工程文件夹，可在选择窗口中新建。")
                    return
                cfg=replace(self.cfg,
                            window_start=date.fromisoformat(dates[0].get()),window_end=date.fromisoformat(dates[1].get()),
                            strict_first_affil=strict.get(),keep_imprecise_dates=keep.get())
                folder=create_run(cfg,start.get().split()[0],target.get().split()[0],project_dir=Path(project.get().strip()))
            except (ValueError,OSError) as exc:
                form_error.set("日期请使用 YYYY-MM-DD 格式，例如 2026-11-01。" if "isoformat" in str(exc) else "工程文件夹不可写或被占用，请另选文件夹。" if isinstance(exc,OSError) else str(exc))
                return
            w.destroy()
            self.load(folder)
        form_error=tk.StringVar()
        ttk.Label(p,textvariable=form_error,foreground="#945318",wraplength=390).grid(row=12,column=0,columnspan=2,sticky="w")
        ttk.Button(p,text="创建任务",style="Primary.TButton",command=go).grid(row=13,column=1,columnspan=2,sticky="e",pady=(12,0))

    def select(self,_=None):
        selected=self.nav.selection()
        if selected and selected[0]!=self.key:
            if self.busy:
                self.nav.selection_set(self.key)
                return
            self.key=selected[0]
            self.canvas.yview_moveto(0)
            self.draw()

    def redraw(self):
        steps=active_steps(self.state)
        for key in IDS:
            phase=self.state["steps"][key]["status"]
            mark={"approved":"✓","review":"●","stale":"!","pending":" "}[phase]
            self.nav.item(key,text=f"{mark}  {LABEL[key]}",tags=("off" if key not in steps else "ok" if phase=="approved" else "alert" if phase in ("review","stale") else "",))
        self.draw()

    def button(self,box,title,fn,enabled=True,primary=False):
        b=ttk.Button(box,text=title,style="Primary.TButton" if primary else "TButton",command=lambda: None if self.busy else fn())
        if not enabled:b.state(["disabled"])
        b.pack(side="left",padx=(0,6))
        return b

    def card(self):
        f=ttk.Frame(self.main,style="Card.TFrame",padding=(14,10))
        f.pack(fill="x",pady=(0,7))
        return f

    def draw(self):
        for child in self.main.winfo_children():child.destroy()
        key=self.key
        rec=self.state["steps"][key] if self.state else {}
        eligible=self.state and key in active_steps(self.state)
        path=self.folder/rec["file"] if rec.get("file") else None
        top=ttk.Frame(self.main)
        top.pack(fill="x")
        ttk.Label(top,text=f"{key}  {NAMES[key]}",style="Title.TLabel").pack(side="left")
        tag=LABELS.get(rec.get("status"),"尚未建任务") if eligible or not self.state else "范围外"
        ttk.Label(top,text=tag,style="Tag.TLabel").pack(side="right")
        ttk.Label(self.main,text=HINT[key],foreground=MUTED).pack(anchor="w",pady=(3,10))
        if not self.state:
            welcome=self.card()
            ttk.Label(welcome,text="从这里开始",style="Section.TLabel").pack(anchor="w")
            ttk.Label(welcome,text="选择左侧起始步骤，新建任务时指定结束步骤和保存目录。",style="Muted.TLabel").pack(anchor="w",pady=5)
            bar=ttk.Frame(welcome,style="Card.TFrame")
            bar.pack(anchor="w",pady=4)
            self.button(bar,"新建任务",self.new,primary=True)
            self.button(bar,"打开已有任务",self.open)
            recent = sorted(self.cfg.output_dir.glob(f"分步核验_*/{STATE}"), reverse=True)[:4]
            pane=self.card()
            if recent:
                ttk.Label(pane,text="最近任务",style="Section.TLabel").pack(anchor="w",pady=(0,5))
                for item in recent:
                    ttk.Button(pane,text=item.parent.name,command=lambda folder=item.parent:self.load(folder)).pack(anchor="w",pady=3)
            else:
                ttk.Label(pane,text="核验时如何交接",style="Section.TLabel").pack(anchor="w",pady=(0,6))
                for title,desc in (("选择输入","原始数据库导出，或上一步已核验的完整工作表。"),
                                   ("核对产物","在内置表格中搜索论文，双击修订字段，保存修改。"),
                                   ("确认版本","确认后得到一份快照，下一步会读取其中保留的记录。")):
                    row=ttk.Frame(pane,style="Card.TFrame")
                    row.pack(fill="x",pady=6)
                    ttk.Label(row,text=title,style="Tag.TLabel").pack(side="left")
                    ttk.Label(row,text=desc,style="Muted.TLabel").pack(side="left",padx=10)
            return
        task=ttk.Frame(self.main)
        task.pack(fill="x",pady=(0,7))
        ttk.Label(task,text=f"任务范围   {self.state.get('start','01')}  →  {self.state.get('target','07')}     ·     已确认 {sum(self.state['steps'][k]['status']=='approved' for k in active_steps(self.state))} / {len(active_steps(self.state))}").pack(side="left")
        self.button(task,"调整终点",self.target)
        src=self.card()
        ttk.Label(src,text="输入工作簿",style="Section.TLabel").pack(anchor="w")
        selected, sheet=self.inputs.get(key,(rec.get("inputs",[]),rec.get("sheet")))
        previous=IDS[IDS.index(key)-1] if key!="01" else None
        if selected:
            desc="、".join(str(x) for x in selected)+(f"    /    {sheet}" if sheet else "")
        elif key=="01":
            desc=("工程文件夹   ·   " if self.state.get("portable") else "文献库   ·   ")+str(self.state["config"]["literature_dir"])
        elif key==self.state.get("start","01"):
            desc="请选择已有的完整 Excel 明细及其工作表。"
        else:
            prev=self.state["steps"][previous]
            desc=f"沿用 {previous} {NAMES[previous]} 的确认快照" + ("   ·   "+Path(prev["snapshot"]).name if prev.get("snapshot") else "   ·   等待上一步确认")
        self.pathline(src,desc)
        bar=ttk.Frame(src,style="Card.TFrame");bar.pack(anchor="w")
        self.button(bar,"选择原始文件（可多选）" if key=="01" else "选择 Excel 和工作表",self.pick,eligible)
        if self.state.get("portable") and key==self.state.get("start"):
            self.button(bar,"重新识别工程文件",lambda:intake.scan(self),eligible)
        else:
            self.button(bar,"恢复默认输入",self.reset_source,eligible and bool(selected))
        self.button(bar,"命名说明",lambda:messagebox.showinfo("输入文件与命名",intake.GUIDE,parent=self.root))
        if key in self.blockers:
            warning=ttk.Frame(src,style="Card.TFrame")
            warning.pack(fill="x",pady=(6,0))
            ttk.Label(warning,text=self.blockers[key],foreground="#925019",background="white",wraplength=530).pack(anchor="w")
        if self.scans.get(key,([],[]))[0]:
            link=ttk.Frame(src,style="Card.TFrame");link.pack(anchor="w",pady=(4,0))
            self.button(link,"核对输入",lambda:intake.choose(self))
        out=self.card()
        ttk.Label(out,text="输出位置",style="Section.TLabel").pack(anchor="w")
        self.pathline(out,str(self.dest.get(key) or rec.get("destination") or self.folder))
        bar=ttk.Frame(out,style="Card.TFrame");bar.pack(anchor="w")
        self.button(bar,"选择保存目录",self.pick_dest,eligible)
        prereqs=eligible and all(self.state["steps"][k]["status"]=="approved" for k in active_steps(self.state)[:active_steps(self.state).index(key)])
        waiting=self.state.get("portable") and key==self.state.get("start") and not selected
        self.button(bar,"重新执行本步" if path else "执行本步",self.run_step,prereqs and not waiting,True)
        if eligible and not prereqs:
            ttk.Label(out,text="等待上一步完成核验。请从左侧选择尚未确认的前置步骤。",style="Muted.TLabel").pack(anchor="w",pady=(4,0))
        result=self.card()
        ttk.Label(result,text="本步产物",style="Section.TLabel").pack(anchor="w")
        if path:
            self.pathline(result,str(path))
            tally=f"版本 {rec['revision']:02d}   ·   {rec['rows']:,} "+("项概况指标" if key=="07" else "条记录")
            if rec.get("status")=="approved":
                tally+="   ·   "+rec.get("reviewer","")+" 已确认"
            elif rec.get("reason"):
                tally+="   ·   "+rec["reason"]
            ttk.Label(result,text=tally,style="Muted.TLabel").pack(anchor="w",pady=(0,6))
        else:
            ttk.Label(result,text="执行本步后，可在这里查看、编辑并确认工作簿。",style="Muted.TLabel").pack(anchor="w",pady=6)
        bar=ttk.Frame(result,style="Card.TFrame");bar.pack(anchor="w")
        self.button(bar,"查看 / 编辑表格",lambda:self.editor(path),bool(path))
        self.button(bar,"在 Excel 中打开",lambda:self.open_excel(path),bool(path))
        self.button(bar,"确认本步",self.confirm,prereqs and rec.get("status")=="review",True)
        bottom=ttk.Frame(self.main)
        bottom.pack(fill="x",pady=(1,0))
        self.button(bottom,"刷新状态",self.reload)
        self.button(bottom,"版本记录",self.history)
        if eligible and key!=active_steps(self.state)[-1]:
            self.button(bottom,"转到下一步 →",lambda:self.nav.selection_set(IDS[IDS.index(key)+1]),rec.get("status")=="approved")
        elif eligible and rec.get("status")=="approved":
            ttk.Label(bottom,text="已到达任务终点",foreground=TEAL).pack(side="left")

    @staticmethod
    def pathline(parent,text):
        var=tk.StringVar(value=text)
        entry=ttk.Entry(parent,textvariable=var,state="readonly")
        entry.var=var
        entry.pack(fill="x",pady=(4,6))
        
    def reset_source(self):
        self.blockers.pop(self.key,None)
        self.options.pop(self.key,None)
        self.scans.pop(self.key,None)
        self.inputs[self.key]=([],None)
        self.draw()

    def pick(self):
        intake.browse(self)

    def pick_dest(self):
        folder=filedialog.askdirectory(title="选择本步输出目录")
        if folder:
            self.dest[self.key]=Path(folder)
            self.draw()

    def target(self):
        w=tk.Toplevel(self.root);w.title("任务终点");w.transient(self.root);w.grab_set()
        p=ttk.Frame(w,padding=18);p.pack()
        v=tk.StringVar(value=LABEL[self.state.get("target","07")])
        ttk.Label(p,text="处理到哪一步结束").pack(anchor="w")
        ttk.Combobox(p,values=[LABEL[k] for k in IDS[IDS.index(self.state.get("start","01")):]],textvariable=v,state="readonly").pack(pady=8)
        def take():
            key=v.get().split()[0]
            w.destroy()
            self.job("更新任务范围",lambda:set_target(self.folder,key),lambda _:self.reload())
        ttk.Button(p,text="保存终点",command=take).pack(anchor="e")

    def run_step(self):
        key=self.key; rec=self.state["steps"][key]
        paths,sheet=self.inputs.get(key,(rec.get("inputs",[]),rec.get("sheet")))
        if key!="01" and self.state.get("start")==key and not paths:
            self.status.set("请先选择起始明细工作簿与工作表。");self.pick();return
        if rec.get("file") and not messagebox.askyesno("重新执行","将创建新的计算版本，旧文件保留。后续步骤需要重新核验。继续？"):
            return
        dst=self.dest.get(key) or rec.get("destination")
        def done(path):
            self.blockers.pop(key,None)
            self.status.set("已生成 "+path.name)
            self.reload()
        options=self.options.get(key,rec.get("raw_options",{}))
        self.blockers.pop(key,None)
        self.job("正在执行 "+NAMES[key],lambda:execute(self.folder,key,inputs=paths,sheet=sheet,output_dir=dst,raw_options=options),done)

    def editor(self,path):
        self.job("正在载入表格",lambda:open_book(path),lambda result:Editor(self,result[0],path,result[1]))

    def open_excel(self,path):
        try:
            if not path.is_file() or path.suffix.lower()!=".xlsx":raise ValueError("产物不是有效的 .xlsx 文件。")
            os.startfile(path)
        except (OSError,ValueError) as exc:
            messagebox.showerror("打开失败",str(exc)+"\n也可以使用内置表格编辑器。")

    def confirm(self):
        key=self.key
        w=tk.Toplevel(self.root);w.title("确认本步");w.transient(self.root);w.grab_set()
        p=ttk.Frame(w,padding=18);p.pack()
        ttk.Label(p,text=f"确认 {LABEL[key]}",style="Title.TLabel").pack(anchor="w")
        ttk.Label(p,text="请先保存表格。确认将保存本次核验的文件快照。").pack(anchor="w",pady=6)
        who=tk.StringVar(value=getpass.getuser());note=tk.StringVar()
        for label,var in [("核验人",who),("备注（可选）",note)]:
            ttk.Label(p,text=label).pack(anchor="w");ttk.Entry(p,textvariable=var,width=44).pack(fill="x",pady=(2,7))
        def go():
            reviewer,remark=who.get().strip(),note.get().strip()
            if not reviewer:return
            w.destroy()
            self.job("正在核验并保存快照",lambda:approve(self.folder,key,reviewer,remark),lambda _:self.reload())
        ttk.Button(p,text="确认并保存快照",style="Primary.TButton",command=go).pack(anchor="e")

    def history(self):
        w=tk.Toplevel(self.root);w.title("版本记录 · "+NAMES[self.key]);w.geometry("810x420")
        grid=ttk.Treeview(w,columns=("time","action","note"),show="headings")
        for c,n,width in [("time","时间",190),("action","操作",145),("note","核验人 / 备注 / 文件",455)]:
            grid.heading(c,text=n);grid.column(c,width=width)
        grid.pack(fill="both",expand=True,padx=12,pady=12)
        files={}
        for e in reversed(self.state["events"]):
            if e["step"]!=self.key:continue
            name=e.get("snapshot") or e.get("file","")
            detail="  ".join(filter(None,[e.get("reviewer"),e.get("note"),"人工修订" if e.get("edited") else "",Path(name).name if name else ""]))
            iid=grid.insert("","end",values=(e["time"],e["action"],detail))
            if name:files[iid]=self.folder/name
        def locate():
            sel=grid.selection()
            if sel and sel[0] in files and files[sel[0]].parent.is_dir():os.startfile(files[sel[0]].parent)
        ttk.Button(w,text="打开所选版本的目录",command=locate).pack(anchor="e",padx=12,pady=(0,12))


def launch():
    from tkinter import messagebox
    root=tk.Tk()
    try:
        configure(root)
        App(root,load_config())
        root.mainloop()
    except Exception as exc:
        messagebox.showerror("启动失败",str(exc),parent=root)
        return 1
    return 0
