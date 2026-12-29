"""输入预检和人工选择窗口，与正式计算使用相同的识别规则。"""
from collections import Counter
from pathlib import Path
import tkinter as tk
from tkinter import filedialog,messagebox,ttk
from .intake import inspect_inputs,input_files,SOURCE_PENDING,WOS

GUIDE = ("Excel 文件和工作表可使用中文、英文、空格或日期命名，例如“十二月检索结果.xlsx”。\n\n"
         "01 识别 WoS、EI 和中文核心导出字段。保留原始表头在第一行。WoS 优先读取每行索引，"
         "多重收录按 SCI、SSCI、CPCI 顺序保留一个来源。缺少索引时可在核对窗口指定，"
         "也可在文件名中使用 SCI、SSCI 或 CPCI。\n\n"
         "02 至 07 使用上一阶段完整的逐篇明细。无论工作表叫什么，都按必需字段识别。"
         "请将 .xls 或 .xlsx 放在工程文件夹第一层，再点“重新识别工程文件”。也可手选其他位置。")


def scan(app, paths=None, *, confirm=False):
    key = app.key
    folder=Path(app.state["config"]["literature_dir"]) if key=="01" else app.folder
    def work():
        try:
            files=list(paths) if paths is not None else input_files(folder)
        except OSError:
            return [],["输入目录不可读取。请重新选择文件或检查文件夹权限。"]
        if not files:
            return [],["等待输入文件。把起始步骤的 .xls 或 .xlsx 放进工程文件夹，点击重新识别，或直接选择文件。"]
        return inspect_inputs(files,key)
    def done(result):
        choices,problems=result
        app.scans[key]=result
        app.inputs[key]=([],None)
        app.options[key]={}
        if not choices:
            app.blockers[key]="\n".join(problems[:6]) or "等待可用工作簿。"
        else:
            needs_choice = (bool(problems) or any(c.fallback==SOURCE_PENDING for c in choices) or
                            (key!="01" and len(choices)>1) or len({c.path for c in choices})!=len(choices))
            if needs_choice or confirm:
                app.blockers[key]="发现可用工作表，请核对输入范围和来源后继续。"
                if problems:app.blockers[key]+="\n"+"\n".join(problems[:3])
                app.draw()
                if confirm: choose(app)
                return
            apply(app,key,choices,[c.fallback for c in choices])
        app.draw()
    app.job("识别输入工作簿",work,done)


def apply(app,key,choices,fallbacks):
    app.inputs[key]=([str(c.path) for c in choices],None if key=="01" else choices[0].sheet)
    app.options[key]={str(c.path):{"sheet":c.sheet,"fallback":f if f in WOS else ""} for c,f in zip(choices,fallbacks)}
    app.blockers.pop(key,None)


def browse(app):
    opts=dict(parent=app.root,initialdir=app.folder,title="选择输入工作簿",filetypes=[("Excel 工作簿","*.xls *.xlsx")])
    files=filedialog.askopenfilenames(**opts) if app.key=="01" else [filedialog.askopenfilename(**opts)]
    if files and all(files):
        scan(app,files,confirm=True)


def choose(app):
    key=app.key
    choices,problems=app.scans.get(key,([],[]))
    if not choices:
        browse(app)
        return
    w=tk.Toplevel(app.root);w.title("核对输入工作表");w.transient(app.root);w.grab_set()
    w.geometry(f"{min(780,w.winfo_screenwidth()-55)}x{min(490,w.winfo_screenheight()-90)}")
    p=ttk.Frame(w,padding=(16,12));p.pack(fill="both",expand=True)
    ttk.Label(p,text="核对输入工作表",style="Title.TLabel").pack(anchor="w")
    ttk.Label(p,text="每个原始文件选择一张明细表。" if key=="01" else "请选择一张已核验的完整明细表。").pack(anchor="w",pady=(2,8))
    bar=ttk.Frame(p);bar.pack(side="bottom",fill="x",pady=8)
    err=tk.StringVar()
    ttk.Label(bar,textvariable=err,foreground="#945318",wraplength=420).pack(side="left")
    area=ttk.Frame(p);area.pack(fill="both",expand=True)
    canvas=tk.Canvas(area,highlightthickness=0,bg="#f1f5f4")
    scroll=ttk.Scrollbar(area,orient="vertical",command=canvas.yview)
    canvas.configure(yscrollcommand=scroll.set)
    scroll.pack(side="right",fill="y");canvas.pack(side="left",fill="both",expand=True)
    body=ttk.Frame(canvas);item=canvas.create_window(0,0,window=body,anchor="nw")
    canvas.bind("<Configure>",lambda e:canvas.itemconfigure(item,width=e.width))
    body.bind("<Configure>",lambda e:canvas.configure(scrollregion=canvas.bbox("all")))
    radio=tk.IntVar(value=0 if len(choices)==1 else -1)
    counts=Counter(c.path for c in choices)
    keep=[];fallback=[]
    for i,c in enumerate(choices):
        row=ttk.Frame(body,padding=6);row.pack(fill="x")
        use=tk.BooleanVar(value=counts[c.path]==1);keep.append(use)
        label=f"{c.path.name}   /   {c.sheet}"
        control=(ttk.Checkbutton(row,text=label,variable=use) if key=="01" else
                 ttk.Radiobutton(row,text=label,variable=radio,value=i))
        control.pack(anchor="w")
        line=ttk.Frame(row);line.pack(fill="x",padx=18)
        ttk.Label(line,text=c.kind+"  ·  "+c.detail,wraplength=440).pack(side="left")
        v=tk.StringVar(value=c.fallback);fallback.append(v)
        if c.kind=="WoS" and c.fallback:
            ttk.Combobox(line,state="readonly",width=10,textvariable=v,values=WOS).pack(side="right")
    if problems:
        ttk.Label(body,text="以下文件未纳入本次输入",font=("Microsoft YaHei UI",10,"bold")).pack(anchor="w",pady=(10,3))
        for issue in problems:
            ttk.Label(body,text=issue,wraplength=625).pack(anchor="w")
    def take():
        indices=[i for i in range(len(choices)) if (keep[i].get() if key=="01" else radio.get()==i)]
        if not indices:err.set("请至少选择一个输入。");return
        selected=[choices[i] for i in indices]
        if len({c.path for c in selected})!=len(selected):
            err.set("同一个文件请选择一张工作表。");return
        values=[fallback[i].get() for i in indices]
        if SOURCE_PENDING in values:err.set("请为缺少索引的 WoS 数据指定来源。");return
        apply(app,key,selected,values)
        w.destroy();app.draw()
    ttk.Button(bar,text="使用所选输入",style="Primary.TButton",command=take).pack(side="right")
