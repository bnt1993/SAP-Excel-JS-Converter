"""SAP Excel -> JS desktop utility. Tkinter GUI, lightweight tray and file monitor."""
from __future__ import annotations

import argparse
import os
import queue
import sys
import threading
import time
import traceback
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog,messagebox,ttk

from converter import PROFILES, latest_source, write_atomic, convert_bytes
from settings import APP_NAME, ROOT, load, save, set_autostart

# Never execute external SAP data. Output is local-only and user-selected.
BG="#0b1220"; SURFACE="#131f32"; LINE="#29405b"; TXT="#eef4fc"; MUTED="#9caec6"; ACCENT="#5daaf5"; GOOD="#55d4a0"; WARN="#f2c46d"


PALETTES = {
    "dark": ("#0b1220", "#131f32", "#29405b", "#eef4fc", "#9caec6", "#5daaf5", "#55d4a0", "#f2c46d"),
    "light": ("#f1f5f9", "#ffffff", "#cbd5e1", "#17263b", "#475569", "#2563eb", "#087443", "#995500"),
}

def set_palette(name):
    global BG, SURFACE, LINE, TXT, MUTED, ACCENT, GOOD, WARN
    BG, SURFACE, LINE, TXT, MUTED, ACCENT, GOOD, WARN = PALETTES.get(name, PALETTES["dark"])


def show_error(exc):
    return str(exc) or type(exc).__name__


class JobDialog(tk.Toplevel):
    def __init__(self, parent,job=None):
        super().__init__(parent)
        self.title("Cấu hình nguồn Excel → JavaScript")
        self.geometry("750x610")
        self.minsize(650,550)
        self.configure(bg=BG)
        self.result=None
        data=job or {}
        self.vars={}
        fields=[("profile","Định dạng JS",data.get("profile","History.js")),("folder","Thư mục Excel",data.get("folder","")),("pattern","Lọc tên tệp (*.xlsx)",data.get("pattern","*.xlsx")),("output","Tệp JS đầu ra",data.get("output","")),("sheet","Tên trang tính (trống: trang đầu)",data.get("sheet","")),("header_row","Dòng tiêu đề",str(data.get("header_row",1))),("variable","Tên biến JS (chỉ tùy chỉnh)",data.get("variable","window.data")),("amount_number_column","Cột giá trị Amount (tùy chọn)",data.get("amount_number_column",""))]
        wrap=tk.Frame(self,bg=BG,padx=20,pady=17);wrap.pack(fill="both",expand=True)
        tk.Label(wrap,text="CẤU HÌNH NGUỒN DỮ LIỆU",fg=TXT,bg=BG,font=("Segoe UI",16,"bold")).pack(anchor="w",pady=(0,14))
        for key,title,val in fields:
            row=tk.Frame(wrap,bg=BG);row.pack(fill="x",pady=4)
            tk.Label(row,text=title,fg=MUTED,bg=BG,width=31,anchor="w",font=("Segoe UI",10)).pack(side="left")
            var=tk.StringVar(value="Tùy chỉnh" if key=="profile" and val=="Tuy chinh" else val);self.vars[key]=var
            if key=="profile":
                widget=ttk.Combobox(row,textvariable=var,values=[p if p!="Tuy chinh" else "Tùy chỉnh" for p in PROFILES],state="readonly")
            else:widget=ttk.Entry(row,textvariable=var)
            widget.pack(side="left",fill="x",expand=True)
            if key=="folder":ttk.Button(row,text="Chọn",command=lambda: self.pick_folder()).pack(side="left",padx=(7,0))
            if key=="output":ttk.Button(row,text="Chọn",command=lambda: self.pick_output()).pack(side="left",padx=(7,0))
        self.enabled=tk.BooleanVar(value=data.get("enabled",True))
        self.strict=tk.BooleanVar(value=data.get("strict",True))
        self.numbers=tk.BooleanVar(value=data.get("keep_numbers",False))
        ttk.Checkbutton(wrap,text="Bật theo dõi nguồn này",variable=self.enabled).pack(anchor="w",pady=(10,2))
        ttk.Checkbutton(wrap,text="Kiểm tra thứ tự và số cột theo định dạng gốc",variable=self.strict).pack(anchor="w",pady=2)
        ttk.Checkbutton(wrap,text="Giữ kiểu số Excel (mặc định là văn bản như VBA)",variable=self.numbers).pack(anchor="w",pady=2)
        tk.Label(wrap,text="Lưu ý: Request.js cần cột File Name; Database có thể có cột trùng tên.\nĐổi tệp .xls sang .xlsx trước khi chuyển. Chỉ ghi JS vào đường dẫn đã chọn.",fg=MUTED,bg=BG,justify="left",font=("Segoe UI",9)).pack(anchor="w",pady=(9,3))
        buttons=tk.Frame(wrap,bg=BG);buttons.pack(side="bottom",fill="x",pady=(12,0))
        ttk.Button(buttons,text="Hủy",command=self.destroy).pack(side="right",padx=5)
        ttk.Button(buttons,text="Lưu cấu hình",command=self.finish).pack(side="right")
        self.transient(parent);self.grab_set();self.focus_force()

    def pick_folder(self):
        folder=filedialog.askdirectory(parent=self)
        if folder:self.vars["folder"].set(folder)
    def pick_output(self):
        profile=self.vars["profile"].get().replace("Tùy chỉnh","Tuy chinh")
        path=filedialog.asksaveasfilename(parent=self,initialfile=profile if profile!="Tuy chinh" else "data.js",filetypes=[("Tất cả tệp","*.*"),("JavaScript","*.js")])
        if path:self.vars["output"].set(path)
    def finish(self):
        values={k:v.get().strip() for k,v in self.vars.items()}
        if values["profile"]=="Tùy chỉnh":values["profile"]="Tuy chinh"
        if not values["folder"] or not values["output"]:
            messagebox.showwarning("Thiếu đường dẫn","Chọn thư mục Excel và tệp JS đầu ra.",parent=self);return
        if not values["pattern"]:values["pattern"]="*.xlsx"
        try:values["header_row"]=int(values["header_row"]);assert values["header_row"]>0
        except Exception:
            messagebox.showerror("Lỗi","Dòng tiêu đề phải là số nguyên dương",parent=self);return
        values["enabled"]=self.enabled.get();values["strict"]=self.strict.get();values["keep_numbers"]=self.numbers.get()
        self.result=values;self.destroy()


class App:
    def __init__(self,hidden=False):
        self.cfg=load();set_palette(self.cfg.get("theme","dark"));self.root=tk.Tk();self.root.title("SAP – Chuyển đổi Excel sang JS")
        self.root.geometry("1380x820");self.root.minsize(1000,650);self.root.configure(bg=BG)
        self.queue=queue.Queue();self.stop=threading.Event();self.busy=set();self.pending={};self.last_converted={};self.seen={};self.pending_since={};self.tray=None;self.tray_available=False
        self.ui()
        self.root.protocol("WM_DELETE_WINDOW",self.hide)
        self.root.after(150,self.drain)
        self.root.after(2000,self.start_monitor)
        self.start_tray()
        if (hidden or self.cfg.get("launch_hidden")) and self.tray_available:
            self.root.withdraw()

    def ui(self):
        self.apply_styles()
        main=tk.Frame(self.root,bg=BG,padx=24,pady=18);main.pack(fill="both",expand=True)
        side=tk.Frame(main,bg=SURFACE,padx=12,pady=16,highlightbackground=LINE,highlightthickness=1);side.pack(side="left",fill="y",padx=(0,16))
        tk.Label(side,text="SAP → JS",bg=SURFACE,fg=ACCENT,font=("Segoe UI",20,"bold")).pack(anchor="w",pady=(0,20))
        for label,fn in [("⌂ Tổng quan",lambda:self.tree.focus_set()),("+ Thêm nguồn",self.add_job),("⚙ Cấu hình nguồn",self.edit_job),("▣ Nơi lưu JS",self.edit_output),("↻ Kiểm tra Excel",self.check_now),("▶ Chuyển tất cả",self.run_all),("≡ Nhật ký",self.open_log)]:
            ttk.Button(side,text=label,command=fn).pack(fill="x",pady=4)
        content=tk.Frame(main,bg=BG);content.pack(side="left",fill="both",expand=True)
        self.build_ui(content)

    def apply_styles(self):
        style=ttk.Style(self.root)
        style.theme_use("clam")
        style.configure("Treeview",background=SURFACE,fieldbackground=SURFACE,foreground=TXT,borderwidth=0,rowheight=37,font=("Segoe UI",10))
        style.configure("Treeview.Heading",background=SURFACE,foreground=TXT,relief="flat",font=("Segoe UI",10,"bold"))
        style.map("Treeview",background=[("selected","#275b8e")],foreground=[("selected","white")])
        style.configure("TButton",font=("Segoe UI",10),padding=9,background=SURFACE,foreground=TXT,bordercolor=LINE)
        style.map("TButton",background=[("active",LINE)])
        style.configure("TEntry",padding=5,fieldbackground=SURFACE,foreground=TXT,insertcolor=TXT)
        style.configure("TCombobox",padding=5,fieldbackground=SURFACE,foreground=TXT,background=SURFACE,arrowcolor=TXT)
        style.map("TCombobox",fieldbackground=[("readonly",SURFACE)],foreground=[("readonly",TXT)])
        style.configure("Horizontal.TProgressbar",background=ACCENT,troughcolor=SURFACE,bordercolor=LINE)
        style.configure("TCheckbutton",background=BG,foreground=TXT,font=("Segoe UI",10))
        style.map("TCheckbutton",background=[("active",BG)],foreground=[("active",TXT)])
    def build_ui(self,main):
        top=tk.Frame(main,bg=BG);top.pack(fill="x")
        tk.Label(top,text="SAP  /  EXCEL → JS",bg=BG,fg=TXT,font=("Segoe UI",22,"bold")).pack(side="left")
        tk.Label(top,text="  •  Tiện ích chạy nền",bg=BG,fg=MUTED,font=("Segoe UI",11)).pack(side="left",pady=7)
        self.state_lbl=tk.Label(top,text="● ĐANG THEO DÕI",bg=BG,fg=GOOD,font=("Segoe UI",10,"bold"));self.state_lbl.pack(side="right")
        tk.Label(main,text="Đọc Excel xuất từ SAP, chuyển đúng định dạng JS, theo dõi nguồn và thông báo cập nhật.",bg=BG,fg=MUTED,font=("Segoe UI",11)).pack(anchor="w",pady=(3,16))
        cards=tk.Frame(main,bg=BG);cards.pack(fill="x",pady=(0,16))
        self.stats={}
        for title,key in [("▣ NGUỒN CẤU HÌNH","jobs"),("◷ CHỜ CẬP NHẬT","pending"),("✓ ĐÃ CHUYỂN PHIÊN NÀY","converted")]:
            box=tk.Frame(cards,bg=SURFACE,padx=16,pady=10,highlightbackground=LINE,highlightthickness=1);box.pack(side="left",fill="x",expand=True,padx=(0,10))
            tk.Label(box,text=title,fg=MUTED,bg=SURFACE,font=("Segoe UI",9,"bold")).pack(anchor="w")
            value=tk.Label(box,text="0",fg=TXT,bg=SURFACE,font=("Segoe UI",22,"bold"));value.pack(anchor="w")
            self.stats[key]=value
        buttons=tk.Frame(main,bg=BG);buttons.pack(fill="x",pady=(0,10))
        for title,fn in [("+ Thêm nguồn",self.add_job),("Sửa cấu hình",self.edit_job),("Nơi lưu JS",self.edit_output),("Xóa nguồn",self.delete_job),("Chuyển đã chọn",self.run_selected)]:
            ttk.Button(buttons,text=title,command=fn).pack(side="left",padx=(0,8))
        tk.Label(main,text="NGUỒN DỮ LIỆU  •  Chọn một dòng để chỉnh sửa đường dẫn",bg=BG,fg=MUTED,font=("Segoe UI",10,"bold")).pack(anchor="w",pady=(2,8))
        table_frame=tk.Frame(main,bg=BG);table_frame.pack(fill="both",expand=True)
        table_frame.grid_rowconfigure(0,weight=1);table_frame.grid_columnconfigure(0,weight=1)
        cols=("profile","folder","pattern","output","status")
        self.tree=ttk.Treeview(table_frame,columns=cols,show="headings",selectmode="browse",height=10)
        for k,title,width in [("profile","ĐỊNH DẠNG",130),("folder","THƯ MỤC EXCEL",260),("pattern","BỘ LỌC TÊN",160),("output","TỆP JS ĐẦU RA",280),("status","TRẠNG THÁI",200)]:
            self.tree.heading(k,text=title);self.tree.column(k,width=width,minwidth=100,stretch=k in ("folder","output"))
        self.tree.tag_configure("pending",foreground=WARN)
        self.tree.tag_configure("ready",foreground=TXT)
        self.tree.tag_configure("success",foreground=GOOD)
        self.tree.tag_configure("busy",foreground=ACCENT)
        self.tree.tag_configure("disabled",foreground=MUTED)
        self.tree.grid(row=0,column=0,sticky="nsew")
        scrollbar=ttk.Scrollbar(table_frame,orient="vertical",command=self.tree.yview);scrollbar.grid(row=0,column=1,sticky="ns");self.tree.configure(yscrollcommand=scrollbar.set)
        horizontal=ttk.Scrollbar(table_frame,orient="horizontal",command=self.tree.xview);horizontal.grid(row=1,column=0,sticky="ew");self.tree.configure(xscrollcommand=horizontal.set)
        self.tree.bind("<Double-1>",lambda _:self.edit_job())
        opts=tk.Frame(main,bg=BG);opts.pack(fill="x",pady=(14,9))
        self.autostart=tk.BooleanVar(value=self.cfg.get("start_with_windows",False))
        self.auto=tk.BooleanVar(value=self.cfg.get("auto_convert",False))
        ttk.Checkbutton(opts,text="Khởi động cùng Windows",variable=self.autostart,command=self.toggle_startup).pack(side="left",padx=(0,10))
        ttk.Checkbutton(opts,text="Tự động chuyển đổi khi có file mới",variable=self.auto,command=self.toggle_auto).pack(side="left",padx=(0,24))
        self.theme_choice=tk.StringVar(value="Sáng" if self.cfg.get("theme")=="light" else "Tối")
        theme=ttk.Combobox(opts,textvariable=self.theme_choice,values=("Sáng","Tối"),state="readonly",width=8)
        theme.pack(side="left",padx=5);theme.bind("<<ComboboxSelected>>",self.change_theme)
        ttk.Button(opts,text="☀ / ☾",command=self.toggle_theme).pack(side="left")
        ttk.Button(opts,text="Mở thư mục nhật ký",command=self.open_log).pack(side="right")
        self.progress=ttk.Progressbar(main,mode="indeterminate");self.progress.pack(fill="x",pady=(0,6))
        self.progress_running=False
        bottom=tk.Frame(main,bg=BG);bottom.pack(fill="x")
        tk.Label(bottom,text="NHẬT KÝ HOẠT ĐỘNG",bg=BG,fg=MUTED,font=("Segoe UI",10,"bold")).pack(anchor="w",pady=(0,5))
        self.logbox=tk.Text(bottom,height=5,bg=SURFACE,fg=TXT,insertbackground=TXT,borderwidth=0,padx=10,pady=8,font=("Consolas",9),state="disabled")
        self.logbox.pack(fill="x")
        self.refresh()
        self.log("Sẵn sàng. Chọn thư mục Excel và nơi xuất file JS ở từng nguồn.")

    def toggle_theme(self):
        self.theme_choice.set("Sáng" if self.cfg.get("theme","dark")=="dark" else "Tối")
        self.change_theme()

    def output_conflict(self,path,exclude=None):
        if not path:return False
        target=os.path.normcase(str(Path(path).resolve()))
        return any(j.get("id")!=exclude and j.get("output") and os.path.normcase(str(Path(j["output"]).resolve()))==target for j in self.cfg["jobs"])

    def edit_output(self):
        job=self.chosen()
        if not job:
            messagebox.showinfo("Nơi lưu JS","Chọn một nguồn trong bảng trước.");return
        old=job.get("output")
        filename=Path(old).name if old else (job["profile"] if job["profile"]!="Tuy chinh" else "data.js")
        path=filedialog.asksaveasfilename(parent=self.root,initialfile=filename,initialdir=str(Path(old).parent) if old else None,filetypes=[("Tất cả tệp","*.*"),("JavaScript","*.js")])
        if not path:return
        if self.output_conflict(path,job["id"]):
            messagebox.showerror("Trùng đường dẫn","Một nguồn khác đã sử dụng file này.");return
        job["output"]=path;self.persist();self.log("Đã chọn nơi lưu "+job["profile"]+": "+path)

    def change_theme(self,event=None):
        old = PALETTES.get(self.cfg.get("theme","dark"), PALETTES["dark"])
        name = "light" if self.theme_choice.get()=="Sáng" else "dark"
        self.cfg["theme"] = name
        set_palette(name)
        colors = dict(zip(old, PALETTES[name]))
        def recolor(widget):
            if not isinstance(widget, ttk.Widget):
                for option in ("background","foreground","highlightbackground","insertbackground"):
                    if option in widget.keys():
                        value = widget.cget(option)
                        if value in colors: widget.configure(**{option:colors[value]})
            for child in widget.winfo_children(): recolor(child)
        recolor(self.root)
        self.apply_styles()
        self.tree.tag_configure("pending",foreground=WARN)
        self.tree.tag_configure("ready",foreground=TXT)
        self.tree.tag_configure("success",foreground=GOOD)
        self.tree.tag_configure("busy",foreground=ACCENT)
        self.tree.tag_configure("disabled",foreground=MUTED)
        self.persist()

    def log(self,msg):
        stamp=datetime.now().strftime("%H:%M:%S");line=f"[{stamp}] {msg}"
        self.logbox.configure(state="normal");self.logbox.insert("end",line+"\n");self.logbox.see("end");self.logbox.configure(state="disabled")
        try:
            ROOT.mkdir(parents=True,exist_ok=True)
            with (ROOT / "activity.log").open("a",encoding="utf-8") as f:f.write(datetime.now().isoformat(timespec="seconds")+" "+msg+"\n")
        except OSError:pass

    def refresh(self):
        selected=self.selected_id()
        for item in self.tree.get_children():self.tree.delete(item)
        for job in self.cfg.get("jobs",[]):
            ident=str(job["id"])
            status,tag=("Tắt","disabled") if not job.get("enabled",True) else ("Đang chuyển đổi","busy") if ident in self.busy else ("⚠ Có Excel mới","pending") if ident in self.pending else ("✓ Đã cập nhật","success") if ident in self.last_converted else ("Đang theo dõi","success") if job.get("folder") and job.get("output") else ("Chưa cấu hình","disabled")
            self.tree.insert("", "end",iid=ident,values=(job.get("profile"),job.get("folder") or "Chưa chọn",job.get("pattern"),job.get("output") or "Chưa chọn",status),tags=(tag,))
        if selected and self.tree.exists(selected):self.tree.selection_set(selected)
        self.stats["jobs"].config(text=str(len(self.cfg["jobs"])))
        self.stats["pending"].config(text=str(len(self.pending)))
        self.stats["converted"].config(text=str(len(self.last_converted)))
        if self.busy and not self.progress_running:
            self.progress.start(12);self.progress_running=True
        elif not self.busy and self.progress_running:
            self.progress.stop();self.progress_running=False

    def selected_id(self):
        a=self.tree.selection();return a[0] if a else None
    def chosen(self):
        ident=self.selected_id()
        return next((j for j in self.cfg["jobs"] if str(j["id"])==ident),None)
    def persist(self):save(self.cfg);self.refresh()
    def add_job(self):
        d=JobDialog(self.root);self.root.wait_window(d)
        if d.result:
            if self.output_conflict(d.result["output"]):
                messagebox.showerror("Trùng đường dẫn","Một nguồn khác đã sử dụng file này.");return
            d.result["id"]=max([j["id"] for j in self.cfg["jobs"]]+[0])+1
            self.cfg["jobs"].append(d.result);self.persist();self.log("Đã thêm nguồn: "+d.result["profile"])
    def edit_job(self):
        old=self.chosen()
        if old is None:
            messagebox.showinfo("Chọn nguồn","Chọn một nguồn dữ liệu để chỉnh sửa.");return
        d=JobDialog(self.root,old);self.root.wait_window(d)
        if d.result:
            if self.output_conflict(d.result["output"],old["id"]):
                messagebox.showerror("Trùng đường dẫn","Một nguồn khác đã sử dụng file này.");return
            d.result["id"]=old["id"]
            self.cfg["jobs"][self.cfg["jobs"].index(old)]=d.result
            ident=str(old["id"]);self.seen.pop(ident,None);self.pending.pop(ident,None)
            self.persist();self.log("Cập nhật cấu hình "+d.result["profile"])
    def delete_job(self):
        job=self.chosen()
        if job and messagebox.askyesno("Xóa nguồn","Xóa cấu hình nguồn này? (Không xóa file Excel/JS)"):
            self.cfg["jobs"].remove(job)
            ident=str(job["id"]);self.pending.pop(ident,None);self.seen.pop(ident,None)
            self.persist()
    def toggle_startup(self):
        on=self.autostart.get()
        try:
            if not set_autostart(on):raise RuntimeError("Chỉ hỗ trợ trên Windows")
            self.cfg["start_with_windows"]=on;self.persist();self.log("Khởi động Windows: "+("BẬT" if on else "TẮT"))
        except Exception as exc:
            self.autostart.set(not on);messagebox.showerror("Khởi động cùng Windows",show_error(exc))
    def toggle_auto(self):
        self.cfg["auto_convert"]=self.auto.get();self.persist()
    def open_log(self):
        ROOT.mkdir(parents=True,exist_ok=True)
        if sys.platform=="win32":os.startfile(ROOT)
        else:messagebox.showinfo("Log",str(ROOT))

    def check_now(self):
        self.scan(force=True)
        self.log("Đã kiểm tra tất cả nguồn.")

    def scan(self,force=False):
        # Detect every matching file (not only the newest). Never parse Excel in scans.
        now=time.monotonic()
        for job in list(self.cfg["jobs"]):
            if not job.get("enabled",True) or not job.get("folder") or not job.get("output"):continue
            ident=str(job["id"])
            try:
                folder=Path(job["folder"])
                if not folder.is_dir():continue
                current={}
                for src in folder.glob(job.get("pattern") or "*.xlsx"):
                    if not src.is_file() or src.name.startswith("~$") or src.suffix.casefold() not in (".xlsx",".xlsm"):continue
                    stat=src.stat()
                    current[str(src)]=(stat.st_size,stat.st_mtime_ns)
                if ident not in self.seen:
                    # Baseline, including an empty directory. Newly arriving files must alert.
                    self.seen[ident]=current
                    continue
                old=self.seen[ident]
                detected=[]
                for path,signature in current.items():
                    if old.get(path)==signature:
                        self.pending_since.pop((ident,path),None)
                        continue
                    waiting=self.pending_since.get((ident,path))
                    if waiting is None or waiting[0]!=signature:
                        self.pending_since[(ident,path)]=(signature,now)
                        continue
                    if now-waiting[1]<2:continue
                    old[path]=signature
                    self.pending_since.pop((ident,path),None)
                    detected.append(Path(path))
                # Forget files that were deleted so same filename arriving later alerts again.
                for path in list(old):
                    if path not in current:old.pop(path,None)
                if detected:
                    detected.sort(key=lambda p:(p.stat().st_mtime_ns,p.name))
                    for src in detected:
                        self.log(f"File Excel mới/thay đổi ({job['profile']}): {src.name}")
                        self.notify("Có Excel mới từ SAP",f"{job['profile']}: {src.name} — sẵn sàng cập nhật JS")
                    selected=detected[-1]
                    self.pending[ident]=str(selected)
                    if self.cfg.get("auto_convert"):
                        # A rule has one output path: only latest changed workbook is converted.
                        self.convert(job,selected)
            except (OSError,ValueError) as exc:
                self.log(f"Không đọc được nguồn {job['profile']}: {show_error(exc)}")
        self.refresh()

    def run_selected(self):
        job=self.chosen()
        if job:self.convert(job)
        else:messagebox.showinfo("Chọn nguồn","Chọn nguồn dữ liệu muốn chuyển đổi.")
    def run_all(self):
        for j in self.cfg["jobs"]:
            if j.get("enabled",True) and j.get("folder") and j.get("output"):self.convert(j)

    def convert(self,job,source=None):
        ident=str(job["id"])
        if ident in self.busy:return
        if not job.get("output") or not job.get("folder"):
            self.log("Chưa khai báo đầy đủ đường dẫn cho "+job["profile"]);return
        src=Path(source) if source else latest_source(Path(job["folder"]),job.get("pattern","*.xlsx"))
        if src is None:
            self.log("Không tìm thấy Excel cho "+job["profile"]);return
        self.busy.add(ident)
        self.refresh()
        def worker():
            try:
                result=write_atomic(src,Path(job["output"]),job["profile"],variable=job.get("variable","window.data"),sheet=job.get("sheet",""),header_row=int(job.get("header_row",1)),strict=bool(job.get("strict",True)),keep_numbers=bool(job.get("keep_numbers",False)),amount_number_column=job.get("amount_number_column",""))
                self.queue.put(("done",ident,job["profile"],str(src),result))
            except Exception as exc:
                self.queue.put(("error",ident,job["profile"],str(src),show_error(exc)))
        threading.Thread(target=worker,daemon=True).start()

    def drain(self):
        try:
            while True:
                evt=self.queue.get_nowait()
                if evt[0]=="done":
                    _,ident,profile,src,result=evt
                    self.busy.discard(ident);self.pending.pop(ident,None)
                    self.last_converted[ident]=datetime.now().isoformat()
                    self.log(f"OK {profile}: {result['count']:,} dòng → {result['output']}")
                    self.notify("Đã cập nhật JS",f"{profile}: {result['count']:,} dòng")
                elif evt[0]=="scan":
                    self.scan(force=False)
                elif evt[0]=="show":
                    self.show()
                elif evt[0]=="quit":
                    self.quit();return
                elif evt[0]=="error":
                    _,ident,profile,src,err=evt;self.busy.discard(ident)
                    self.log(f"LỖI {profile}: {err}")
                    self.notify("Chuyển đổi JS thất bại",f"{profile}: {err[:110]}")
                self.refresh()
        except queue.Empty:pass
        if not self.stop.is_set():self.root.after(200,self.drain)

    def start_monitor(self):
        def monitor():
            # File checking is marshaled to UI thread, avoiding Tk calls from worker.
            while not self.stop.wait(max(2,int(self.cfg.get("poll_seconds",5)))):
                self.queue.put(("scan",))
        threading.Thread(target=monitor,daemon=True).start()

    def notify(self,title,body):
        if self.tray:
            try:
                if self.tray.HAS_NOTIFICATION:self.tray.notify(body,title);return
            except Exception:pass
        # Notification fallback is a visible UI status rather than noisy modal dialogs.

    def start_tray(self):
        try:
            import pystray
            from PIL import Image,ImageDraw
            im=Image.new("RGBA",(64,64),(15,28,48,255));dr=ImageDraw.Draw(im)
            dr.rounded_rectangle((5,6,59,58),radius=12,fill=(54,150,219,255))
            dr.rectangle((16,20,48,26),fill="white");dr.rectangle((16,30,48,36),fill="white");dr.rectangle((16,40,38,46),fill="white")
            menu=pystray.Menu(pystray.MenuItem("Mở ứng dụng",lambda icon,item:self.queue.put(("show",)),default=True),pystray.MenuItem("Kiểm tra Excel",lambda icon,item:self.queue.put(("scan",))),pystray.MenuItem("Thoát hoàn toàn",lambda icon,item:self.queue.put(("quit",))))
            self.tray=pystray.Icon("sap_excel_js",im,APP_NAME,menu)
            threading.Thread(target=self.tray.run,daemon=True).start();self.tray_available=True
        except Exception as exc:
            self.log("Khay hệ thống không khả dụng: "+show_error(exc))
    def hide(self):
        if self.tray_available:
            self.root.withdraw();self.log("Ứng dụng đã thu nhỏ xuống khay hệ thống.")
        else:self.quit()
    def show(self):
        self.root.deiconify();self.root.lift();self.root.focus_force()
    def quit(self):
        self.stop.set()
        if self.tray:
            try:self.tray.stop()
            except Exception:pass
        self.root.destroy()
    def mainloop(self):self.root.mainloop()


def main():
    parser=argparse.ArgumentParser();parser.add_argument("--minimized",action="store_true");args=parser.parse_args()
    # Single instance for Windows; prevents duplicate watchers after reboot.
    if sys.platform=="win32":
        import ctypes
        from ctypes import wintypes
        kernel=ctypes.WinDLL("kernel32",use_last_error=True)
        kernel.CreateMutexW.argtypes=[ctypes.c_void_p,wintypes.BOOL,wintypes.LPCWSTR]
        kernel.CreateMutexW.restype=wintypes.HANDLE
        handle=kernel.CreateMutexW(None,True,"Local\\SAPExcelJSConverter_2026")
        if ctypes.get_last_error()==183:
            tk.Tk().withdraw();messagebox.showinfo(APP_NAME,"Ứng dụng đang chạy dưới khay hệ thống.")
            return
    App(args.minimized).mainloop()

if __name__=="__main__":main()
