import os
import sys
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, simpledialog
from pathlib import Path
from datetime import datetime
from storage import Workspace, PPT, XLS, kind, LIBRARIES

BG="#f5f7fb"; WHITE="#ffffff"; INK="#172b42"; MUTED="#60758a"; LINE="#dce4ed"
BLUE="#2259ce"; PALE="#eaf0ff"; GREEN="#18805b"; ORANGE="#b85c28"
FONT="Segoe UI"
TABS=[("bubble","Bubble Drawings","PowerPoint library"),("data","Datasheets","Excel library"),("projects","Projects","Custom project folders")]
def resource(name):
    return Path(getattr(sys,"_MEIPASS",Path(__file__).parent)) / name
def data_root():
    if sys.platform=="win32":
        return Path(os.environ.get("LOCALAPPDATA",str(Path.home()))) / "Metrology Workspace"
    if sys.platform=="darwin":
        return Path.home() / "Library" / "Application Support" / "Metrology Workspace"
    return Path(os.environ.get("XDG_DATA_HOME",str(Path.home()/".local/share"))) / "metrology-workspace"
def size_text(n):
    if n < 1024: return f"{n} B"
    if n < 1024**2: return f"{n/1024:.1f} KB"
    if n < 1024**3: return f"{n/1024**2:.1f} MB"
    return f"{n/1024**3:.1f} GB"
def launch(path):
    if sys.platform=="win32": os.startfile(str(path))
    else: subprocess.Popen(["open" if sys.platform=="darwin" else "xdg-open",str(path)])

class App:
    def __init__(self,root):
        self.root=root
        self.store=Workspace(data_root())
        self.tab="bubble"; self.folder=None; self.cols=0
        root.title("Metrology Workspace")
        root.geometry("1220x800"); root.minsize(830,600); root.configure(bg=BG)
        if resource("icon.ico").exists() and sys.platform=="win32":
            root.iconbitmap(str(resource("icon.ico")))
        root.protocol("WM_DELETE_WINDOW",self.close)
        self.search=tk.StringVar(); self.sort=tk.StringVar(value="Newest first")
        self.status=tk.StringVar(value="Ready")
        self.search.trace_add("write",lambda *_:self.render())
        self.sort.trace_add("write",lambda *_:self.render())
        style=ttk.Style(root); style.theme_use("clam")
        style.configure("TCombobox",padding=7,fieldbackground=WHITE,background=WHITE,
                        foreground=INK,arrowcolor=MUTED,bordercolor=LINE)
        self.header()
        self.footer()
        self.body=tk.Frame(root,bg=BG); self.body.pack(fill="both",expand=True,padx=34,pady=(26,12))
        self.heading=tk.Frame(self.body,bg=BG); self.heading.pack(fill="x")
        self.actions=tk.Frame(self.heading,bg=BG); self.actions.pack(side="right",anchor="n")
        self.headtext=tk.Frame(self.heading,bg=BG); self.headtext.pack(side="left",fill="x",expand=True)
        self.toolbar=tk.Frame(self.body,bg=BG); self.toolbar.pack(fill="x",pady=(20,15))
        searchbox=tk.Frame(self.toolbar,bg=WHITE,highlightbackground=LINE,highlightthickness=1)
        searchbox.pack(side="left",fill="x",expand=True)
        self.label(searchbox,"Search",10,MUTED,WHITE).pack(side="left",padx=12)
        entry=tk.Entry(searchbox,textvariable=self.search,bd=0,bg=WHITE,fg=INK,font=(FONT,11),
                       insertbackground=INK)
        entry.pack(side="left",fill="x",expand=True,ipady=10,padx=(0,10))
        self.button(searchbox,"Clear",lambda:self.search.set(""),small=True).pack(side="right",padx=5,pady=5)
        self.combo=ttk.Combobox(self.toolbar,textvariable=self.sort,state="readonly",width=16,
                        values=["Newest first","Name A–Z","Name Z–A","Largest first"])
        self.combo.pack(side="right",padx=(14,0))
        self.meta=self.label(self.body,"",10,MUTED,BG); self.meta.pack(anchor="w",pady=(0,10))
        scrollframe=tk.Frame(self.body,bg=BG); scrollframe.pack(fill="both",expand=True)
        self.canvas=tk.Canvas(scrollframe,bg=BG,highlightthickness=0,bd=0)
        bar=ttk.Scrollbar(scrollframe,orient="vertical",command=self.canvas.yview)
        self.canvas.configure(yscrollcommand=bar.set)
        bar.pack(side="right",fill="y"); self.canvas.pack(side="left",fill="both",expand=True)
        self.grid=tk.Frame(self.canvas,bg=BG)
        self.window=self.canvas.create_window((0,0),window=self.grid,anchor="nw")
        self.grid.bind("<Configure>",lambda e:self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>",self.resize)
        root.bind_all("<MouseWheel>",self.wheel)
        root.bind("<Control-f>",lambda e:entry.focus_set())
        root.bind("<Control-o>",lambda e:self.upload())
        self.navigate("bubble")
    def label(self,parent,text,sz=11,fg=INK,bg=WHITE,bold=False,**kw):
        return tk.Label(parent,text=text,font=(FONT,sz,"bold" if bold else "normal"),fg=fg,bg=bg,**kw)
    def button(self,parent,text,cmd,primary=False,small=False):
        bg=BLUE if primary else WHITE; fg=WHITE if primary else INK
        b=tk.Button(parent,text=text,command=cmd,bd=0,relief="flat",cursor="hand2",
                    bg=bg,fg=fg,activebackground="#1849af" if primary else PALE,
                    activeforeground=fg,font=(FONT,10,"bold"),padx=10 if small else 18,pady=5 if small else 10,
                    highlightthickness=1,highlightbackground=BLUE if primary else LINE)
        return b
    def header(self):
        outer=tk.Frame(self.root,bg=WHITE,highlightbackground=LINE,highlightthickness=1)
        outer.pack(fill="x")
        brand=tk.Frame(outer,bg=WHITE); brand.pack(fill="x",padx=34,pady=(19,16))
        logo=tk.Canvas(brand,width=48,height=48,bg=WHITE,highlightthickness=0)
        logo.pack(side="left",padx=(0,13))
        logo.create_rectangle(3,3,45,45,fill=BLUE,outline="")
        logo.create_oval(12,12,36,36,outline=WHITE,width=2)
        logo.create_line(24,8,24,40,fill=WHITE,width=2)
        logo.create_line(8,24,40,24,fill=WHITE,width=2)
        logo.create_oval(20,20,28,28,fill=WHITE,outline="")
        names=tk.Frame(brand,bg=WHITE); names.pack(side="left")
        self.label(names,"METROLOGY",10,BLUE,WHITE,True).pack(anchor="w")
        self.label(names,"Workspace",22,INK,WHITE,True).pack(anchor="w")
        self.button(brand,"Open storage",lambda:self.safe(lambda:launch(self.store.root))).pack(side="right")
        self.label(brand,"LOCAL WORKSPACE",9,MUTED,WHITE,True).pack(side="right",padx=16)
        nav=tk.Frame(outer,bg=WHITE); nav.pack(fill="x",padx=34)
        self.nav={}
        for key,name,_ in TABS:
            wrap=tk.Frame(nav,bg=WHITE); wrap.pack(side="left",padx=(0,14))
            b=tk.Button(wrap,text=name,command=lambda k=key:self.navigate(k),font=(FONT,12,"bold"),
                        bg=WHITE,fg=MUTED,bd=0,activebackground=PALE,cursor="hand2",padx=18,pady=13)
            b.pack(fill="x")
            mark=tk.Frame(wrap,bg=WHITE,height=3); mark.pack(fill="x")
            self.nav[key]=(b,mark)
    def footer(self):
        bar=tk.Frame(self.root,bg=WHITE,highlightbackground=LINE,highlightthickness=1)
        bar.pack(side="bottom",fill="x")
        tk.Label(bar,textvariable=self.status,bg=WHITE,fg=MUTED,font=(FONT,10)).pack(side="left",padx=34,pady=10)
        self.label(bar,"Local files • No cloud sync   |   v1.0",10,MUTED,WHITE).pack(side="right",padx=34)
    def navigate(self,tab,folder=None):
        self.tab=tab; self.folder=folder
        for key,(b,mark) in self.nav.items():
            b.configure(fg=BLUE if key==tab else MUTED,bg=PALE if key==tab else WHITE)
            mark.configure(bg=BLUE if key==tab else WHITE)
        self.search.set("")
        self.refresh_heading(); self.render(); self.canvas.yview_moveto(0)
    def refresh_heading(self):
        for parent in (self.headtext,self.actions):
            for w in parent.winfo_children(): w.destroy()
        if self.tab=="projects" and self.folder:
            name=next((x["name"] for x in self.store.folders() if x["id"]==self.folder),"Project")
            tk.Button(self.headtext,text="‹  All projects",command=lambda:self.navigate("projects"),
                      bg=BG,fg=BLUE,activebackground=PALE,bd=0,cursor="hand2",font=(FONT,10,"bold")).pack(anchor="w")
            title=name; sub="Project folder  •  Any file type"
        elif self.tab=="projects":
            title="Projects"; sub="Create folders and organize related files together."
        else:
            title=LIBRARIES[self.tab]
            sub="PowerPoint presentations only" if self.tab=="bubble" else "Excel workbooks only"
        self.label(self.headtext,title,27,INK,BG,True).pack(anchor="w")
        self.label(self.headtext,sub,11,MUTED,BG).pack(anchor="w",pady=(4,0))
        if self.tab=="projects" and not self.folder:
            self.button(self.actions,"+  New folder",self.new_folder,True).pack(side="right")
        else:
            self.button(self.actions,"+  Upload files",self.upload,True).pack(side="right")
    def resize(self,event):
        self.canvas.itemconfigure(self.window,width=event.width)
        cols=max(2,event.width//245)
        if cols!=self.cols:
            self.cols=cols; self.render()
    def wheel(self,event):
        x,y=self.root.winfo_pointerxy()
        if self.canvas.winfo_rootx()<=x<=self.canvas.winfo_rootx()+self.canvas.winfo_width() and self.canvas.winfo_rooty()<=y<=self.canvas.winfo_rooty()+self.canvas.winfo_height():
            self.canvas.yview_scroll(-int(event.delta/120),"units")
    def render(self):
        if not hasattr(self,"grid"): return
        for w in self.grid.winfo_children(): w.destroy()
        cols=self.cols or 4
        for i in range(12): self.grid.columnconfigure(i,weight=1 if i<cols else 0,uniform="cards" if i<cols else "")
        folders=self.tab=="projects" and not self.folder
        rows=list(self.store.folders() if folders else self.store.files(self.tab,self.folder))
        total=len(rows); query=self.search.get().strip().casefold()
        rows=[r for r in rows if query in r["name"].casefold()]
        order=self.sort.get()
        if folders:
            rows.sort(key=lambda r:r["name"].casefold(),reverse=order=="Name Z–A")
            if order=="Largest first": rows.sort(key=lambda r:r["count"],reverse=True)
        elif order.startswith("Name"):
            rows.sort(key=lambda r:r["name"].casefold(),reverse=order=="Name Z–A")
        elif order=="Largest first": rows.sort(key=lambda r:r["size"],reverse=True)
        noun="folder" if folders else "file"
        self.meta.configure(text=f"{len(rows)} of {total} {noun}{'' if total==1 else 's'}  •  Grid view")
        if not rows:
            box=tk.Frame(self.grid,bg=WHITE,highlightbackground=LINE,highlightthickness=1)
            box.grid(row=0,column=0,columnspan=cols,sticky="ew",pady=8)
            self.label(box,"No matches" if query else "Your workspace is ready",18,INK,WHITE,True).pack(pady=(48,8))
            self.label(box,"Try a different search." if query else ("Create a project folder to get started." if folders else "Import your first file to this library or folder."),11,MUTED,WHITE).pack()
            if not query: self.button(box,"+  New folder" if folders else "+  Upload files",self.new_folder if folders else self.upload,True).pack(pady=(20,42))
            else: self.label(box,"",10,MUTED,WHITE).pack(pady=12)
        for idx,row in enumerate(rows):
            card=self.card(row,folders); card.grid(row=idx//cols,column=idx%cols,sticky="nsew",padx=(0,12),pady=(0,12))
        self.grid.update_idletasks()
        self.canvas.configure(scrollregion=self.canvas.bbox("all"))
    def card(self,row,is_folder):
        card=tk.Frame(self.grid,bg=WHITE,highlightbackground=LINE,highlightthickness=1)
        kindname="folder" if is_folder else kind(row["name"])
        accent,light,tag={"folder":(BLUE,PALE,"PROJECT"),"bubble":(ORANGE,"#fff0e7","POWERPOINT"),
                          "data":(GREEN,"#e8f5ef","EXCEL"),"other":(MUTED,"#edf1f6","FILE")}[kindname]
        top=tk.Frame(card,bg=light,height=113); top.pack(fill="x",padx=11,pady=(11,0)); top.pack_propagate(False)
        art=tk.Canvas(top,width=80,height=78,bg=light,highlightthickness=0); art.pack(pady=7)
        if is_folder:
            art.create_polygon(10,25,10,15,34,15,43,25,70,25,70,63,10,63,fill=accent,outline="")
            art.create_rectangle(14,32,66,60,fill="#75a0f7",outline="")
        else:
            art.create_polygon(20,6,49,6,62,19,62,70,20,70,fill=WHITE,outline=accent,width=2)
            art.create_line(49,6,49,19,62,19,fill=accent,width=2)
            if kindname=="data":
                for i in range(3):
                    for j in range(3): art.create_rectangle(27+j*10,30+i*9,37+j*10,39+i*9,outline=accent)
            elif kindname=="bubble":
                art.create_rectangle(27,30,54,53,outline=accent,width=2)
                art.create_oval(33,35,45,47,fill=accent,outline="")
                art.create_line(27,60,52,60,fill=accent,width=2)
            else:
                for y in (32,42,52): art.create_line(27,y,53,y,fill=accent,width=2)
        inner=tk.Frame(card,bg=WHITE); inner.pack(fill="both",expand=True,padx=13,pady=11)
        self.label(inner,tag,9,accent,WHITE,True).pack(anchor="w")
        name=row["name"]
        shown=name if len(name)<=48 else name[:45]+"…"
        title=self.label(inner,shown,12,INK,WHITE,True,anchor="w",justify="left",wraplength=190)
        title.pack(fill="x",pady=(5,3))
        if is_folder: detail=f'{row["count"]} file'+("" if row["count"]==1 else "s")
        else:
            date=datetime.fromisoformat(row["added"]).astimezone().strftime("%b %d, %Y")
            detail=size_text(row["size"])+"  •  "+date
        self.label(inner,detail,9,MUTED,WHITE).pack(anchor="w",pady=(0,9))
        controls=tk.Frame(inner,bg=WHITE); controls.pack(fill="x",side="bottom")
        openfn=(lambda:self.navigate("projects",row["id"])) if is_folder else (lambda:self.safe(lambda:launch(self.store.path(row["id"]))))
        self.button(controls,"Open",openfn,small=True).pack(side="left")
        menu=tk.Menu(card,tearoff=False)
        if is_folder:
            menu.add_command(label="Rename folder",command=lambda:self.rename_folder(row))
            menu.add_command(label="Delete empty folder",command=lambda:self.delete_folder(row))
        else:
            menu.add_command(label="Move to…",command=lambda:self.move_dialog(row))
            menu.add_command(label="Save a copy…",command=lambda:self.save_copy(row))
            menu.add_separator(); menu.add_command(label="Remove from workspace",command=lambda:self.remove(row))
        more=self.button(controls,"⋯",lambda:None,small=True); more.pack(side="right")
        more.configure(command=lambda:menu.tk_popup(more.winfo_rootx(),more.winfo_rooty()+more.winfo_height()))
        for widget in (card,top,art,title):
            widget.bind("<Double-Button-1>",lambda e:openfn())
            widget.bind("<Button-3>",lambda e:menu.tk_popup(e.x_root,e.y_root))
        return card
    def safe(self,fn):
        try: return fn()
        except Exception as exc: messagebox.showerror("Metrology Workspace",str(exc),parent=self.root)
    def new_folder(self):
        name=simpledialog.askstring("New project folder","Folder name:",parent=self.root)
        if name is not None:
            ident=self.safe(lambda:self.store.add_folder(name))
            if ident:
                self.status.set("Project folder created."); self.navigate("projects",ident)
    def rename_folder(self,row):
        name=simpledialog.askstring("Rename folder","Folder name:",initialvalue=row["name"],parent=self.root)
        if name is not None:
            self.safe(lambda:self.store.rename_folder(row["id"],name)); self.render()
    def delete_folder(self,row):
        if messagebox.askyesno("Delete folder",f'Delete empty folder "{row["name"]}"?',parent=self.root):
            self.safe(lambda:self.store.delete_folder(row["id"])); self.render()
    def upload(self):
        if self.tab=="projects" and not self.folder:
            messagebox.showinfo("Choose a folder","Open or create a project folder before uploading.",parent=self.root); return
        filters=[("All files","*")]
        if self.tab in LIBRARIES:
            suffixes=PPT if self.tab=="bubble" else XLS
            filters=[("PowerPoint files" if self.tab=="bubble" else "Excel files"," ".join("*"+s for s in sorted(suffixes))),("All files","*")]
        paths=filedialog.askopenfilenames(parent=self.root,title="Import files into workspace",filetypes=filters)
        if not paths: return
        good=0; errors=[]
        for path in paths:
            try: self.store.import_file(path,self.tab,self.folder); good+=1
            except Exception as exc: errors.append(Path(path).name+": "+str(exc))
        self.status.set(f"Imported {good} file(s). Originals unchanged.")
        self.render()
        if errors: messagebox.showwarning("Some files were not imported","\n".join(errors[:12])+
            (f"\n… and {len(errors)-12} more" if len(errors)>12 else ""),parent=self.root)
    def move_dialog(self,row):
        destinations=[]
        if kind(row["name"]) in LIBRARIES:
            k=kind(row["name"])
            if row["location"]!=k: destinations.append((LIBRARIES[k],k,None))
        for folder in self.store.folders():
            if folder["id"]!=row["folder"]: destinations.append(("Project / "+folder["name"],"projects",folder["id"]))
        if not destinations:
            messagebox.showinfo("Move file","Create another project folder first.",parent=self.root); return
        dlg=tk.Toplevel(self.root); dlg.title("Move file"); dlg.configure(bg=WHITE); dlg.transient(self.root); dlg.resizable(False,False)
        self.label(dlg,"Move to…",20,INK,WHITE,True).pack(anchor="w",padx=24,pady=(22,8))
        self.label(dlg,row["name"],10,MUTED,WHITE,wraplength=360,justify="left").pack(anchor="w",padx=24)
        lb=tk.Listbox(dlg,font=(FONT,11),width=42,height=min(8,len(destinations)),bd=1,relief="solid",selectbackground=BLUE)
        lb.pack(padx=24,pady=16)
        for name,_,_ in destinations: lb.insert("end",name)
        lb.selection_set(0)
        def move():
            if not lb.curselection(): return
            name,loc,folder=destinations[lb.curselection()[0]]
            try: self.store.move(row["id"],loc,folder)
            except Exception as exc: messagebox.showerror("Move failed",str(exc),parent=dlg); return
            dlg.destroy(); self.status.set("Moved to "+name); self.render()
        foot=tk.Frame(dlg,bg=WHITE); foot.pack(fill="x",padx=24,pady=(0,20))
        self.button(foot,"Cancel",dlg.destroy).pack(side="right")
        self.button(foot,"Move file",move,True).pack(side="right",padx=8)
        lb.bind("<Double-Button-1>",lambda e:move()); dlg.bind("<Escape>",lambda e:dlg.destroy())
        dlg.grab_set(); lb.focus_set()
    def save_copy(self,row):
        path=filedialog.asksaveasfilename(parent=self.root,initialfile=row["name"])
        if path:
            import shutil
            self.safe(lambda:shutil.copy2(self.store.path(row["id"]),path))
    def remove(self,row):
        if messagebox.askyesno("Remove file",f'Remove "{row["name"]}" from this workspace?\nA recoverable copy is kept in the local Removed folder.',parent=self.root):
            self.safe(lambda:self.store.remove(row["id"])); self.render()
    def close(self):
        self.store.close(); self.root.destroy()

if __name__=="__main__":
    root=tk.Tk()
    try: app=App(root)
    except Exception as exc:
        messagebox.showerror("Could not open workspace",str(exc),parent=root)
        root.destroy()
    else: root.mainloop()
