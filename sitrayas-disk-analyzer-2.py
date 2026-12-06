#!/usr/bin/python3
import os, stat, threading, queue, csv, tkinter as tk, hashlib, json, sqlite3, subprocess, argparse, datetime, html, heapq, shutil
from tkinter import ttk, filedialog, messagebox
from collections import defaultdict
from pathlib import Path

def fmt(n):
    for u in ('B','KiB','MiB','GiB','TiB','PiB'):
        if abs(n)<1024 or u=='PiB': return f'{n:.1f} {u}'
        n/=1024
class Node:
    def __init__(self,path,folder=True):
        self.path=path; self.folder=folder; self.size=0; self.allocated=0; self.files=0; self.children=[]; self.errors=0; self.sig=None

def walk(root):
    stack=[root]
    while stack:
        n=stack.pop(); yield n; stack.extend(n.children)
def signature(s): return (s.st_dev,s.st_ino,s.st_size,s.st_mtime_ns,s.st_ctime_ns)
def scan(p,cancel,progress=lambda n:None):
    root=Node(p); count=0; seen=set(); dev=os.stat(p).st_dev; stack=[(root,False)]
    while stack:
        if cancel.is_set(): return None
        n,done=stack.pop()
        if done:
            for ch in n.children: n.size+=ch.size; n.allocated+=ch.allocated; n.files+=ch.files; n.errors+=ch.errors
            continue
        stack.append((n,True))
        try:
            with os.scandir(n.path) as entries:
                for e in entries:
                    if cancel.is_set(): return None
                    try:
                        s=e.stat(follow_symlinks=False)
                        if s.st_dev!=dev: continue
                        if stat.S_ISDIR(s.st_mode):
                            ch=Node(e.path); n.children.append(ch); stack.append((ch,False))
                        elif stat.S_ISREG(s.st_mode):
                            ch=Node(e.path,False); ch.size=s.st_size; ch.allocated=s.st_blocks*512; ch.files=1; ch.sig=signature(s)
                            if s.st_nlink>1:
                                k=(s.st_dev,s.st_ino)
                                if k in seen: ch.allocated=0
                                else: seen.add(k)
                            n.children.append(ch); count+=1
                            if count%1000==0: progress(count)
                    except OSError: n.errors+=1
        except OSError: n.errors+=1
    return root

def digest(n,cancel):
    h=hashlib.sha256()
    with os.fdopen(os.open(n.path,os.O_RDONLY|os.O_NOFOLLOW|os.O_NONBLOCK),'rb') as f:
        if signature(os.fstat(f.fileno()))!=n.sig: raise OSError('Archivo cambiado')
        while True:
            if cancel.is_set(): raise InterruptedError()
            b=f.read(1024*1024)
            if not b: break
            h.update(b)
        if signature(os.fstat(f.fileno()))!=n.sig: raise OSError('Archivo cambiado')
    return h.hexdigest()
def duplicates(root,cancel,progress=lambda n:None):
    sizes=defaultdict(list); seen=set(); errors=0
    for n in walk(root):
        if cancel.is_set(): return None
        if not n.folder and n.size and n.sig[:2] not in seen: sizes[n.size].append(n); seen.add(n.sig[:2])
    groups=[]; count=0
    for candidates in sizes.values():
        if len(candidates)<2: continue
        hashes=defaultdict(list)
        for n in candidates:
            if cancel.is_set(): return None
            try: hashes[digest(n,cancel)].append(n)
            except InterruptedError: return None
            except OSError: errors+=1
            count+=1
            if count%20==0: progress(count)
        groups.extend(g for g in hashes.values() if len(g)>1)
    return sorted(groups,key=lambda g:g[0].size*(len(g)-1),reverse=True),errors

def db():
    p=Path(os.environ.get('XDG_DATA_HOME',Path.home()/'.local/share'))/'sitrayas-disk-analyzer'; p.mkdir(parents=True,exist_ok=True)
    c=sqlite3.connect(p/'history.db'); c.execute('CREATE TABLE IF NOT EXISTS history (date TEXT,path TEXT,size INTEGER,allocated INTEGER,files INTEGER,errors INTEGER)'); return c

def snapshot(root):
    with db() as c: c.execute('INSERT INTO history VALUES (?,?,?,?,?,?)',(datetime.datetime.now().isoformat(timespec='seconds'),root.path,root.size,root.allocated,root.files,root.errors))

def rows(root,scope='all',limit=1000):
    ns=walk(root)
    if scope=='folders': ns=(n for n in ns if n.folder)
    if scope=='largest': ns=heapq.nlargest(limit,(n for n in ns if not n.folder),key=lambda n:n.size)
    for n in ns: yield [n.path,'Carpeta' if n.folder else 'Archivo',n.size,n.allocated,n.files,n.errors]
HEAD=['Ruta','Tipo','Bytes','Bytes asignados','Archivos','Errores']
def export(root,path,scope='all',limit=1000):
    ext=Path(path).suffix.lower(); data=rows(root,scope,limit)
    if ext=='.csv':
        with open(path,'w',encoding='utf-8-sig',newline='') as f:
            w=csv.writer(f); w.writerow(HEAD); w.writerows(data)
    elif ext=='.html':
        with open(path,'w',encoding='utf-8') as f:
            f.write('<!doctype html><meta charset="utf-8"><title>Informe Sitrayas</title><style>body{font:15px sans-serif;margin:32px}table{border-collapse:collapse;width:100%}td,th{padding:8px;border-bottom:1px solid #ddd;text-align:left}th{background:#17334b;color:white}</style><h1>Informe de almacenamiento</h1><p>'+html.escape(root.path)+' — '+fmt(root.size)+'</p><table><thead><tr>'+''.join('<th>'+x+'</th>' for x in HEAD)+'</tr></thead><tbody>')
            for row in data: f.write('<tr>'+''.join('<td>'+html.escape(str(x))+'</td>' for x in row)+'</tr>')
            f.write('</tbody></table>')
    elif ext=='.xlsx':
        from openpyxl import Workbook
        from openpyxl.cell import WriteOnlyCell
        from openpyxl.styles import Font,PatternFill
        w=Workbook(write_only=True); s=w.create_sheet('Análisis'); s.freeze_panes='A2'; s.column_dimensions['A'].width=80
        for col in 'BCDEF': s.column_dimensions[col].width=20
        def header(s):
            cells=[]
            for x in HEAD:
                c=WriteOnlyCell(s,value=x); c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor='17334B'); cells.append(c)
            s.append(cells)
        header(s); count=1
        for row in data:
            if count>=1048576: s=w.create_sheet(); header(s); count=1
            cells=[]
            for x in row:
                c=WriteOnlyCell(s,value=x)
                if isinstance(x,str): c.data_type='s'
                cells.append(c)
            s.append(cells); count+=1
        w.save(path)
    elif ext=='.pdf':
        from reportlab.pdfgen import canvas
        from reportlab.lib.pagesizes import A4,landscape
        from reportlab.pdfbase import pdfmetrics
        from reportlab.pdfbase.ttfonts import TTFont
        pdfmetrics.registerFont(TTFont('DejaVu','/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf'))
        c=canvas.Canvas(path,pagesize=landscape(A4)); W,H=landscape(A4)
        def page():
            c.setFont('DejaVu',15); c.drawString(28,H-30,'SITRAYAS · Informe de almacenamiento'); c.setFont('DejaVu',9); c.drawString(28,H-48,fmt(root.size)+' | '+str(root.files)+' archivos | '+str(root.errors)+' errores'); return H-70
        y=page()
        for row in data:
            line=f'{row[1]} | {fmt(row[2])} | {row[0]}'
            while line:
                if y<30: c.showPage(); y=page()
                k=min(len(line),130)
                while k>1 and pdfmetrics.stringWidth(line[:k],'DejaVu',9)>W-56:k-=1
                c.drawString(28,y,line[:k]); line=line[k:]; y-=13
        c.save()
    else: raise ValueError('Formato no compatible')

def mounts():
    out=[]; seen=set()
    try:
        j=json.loads(subprocess.check_output(['lsblk','-J','-o','NAME,SIZE,FSTYPE,LABEL,MOUNTPOINTS'],text=True))
        def visit(items):
            for d in items:
                for p in d.get('mountpoints') or []:
                    if p and os.path.isdir(p) and p not in seen and not p.startswith('/snap/'):
                        seen.add(p); out.append((f"{d.get('label') or d['name']} · {d['size']} · {p}",p))
                visit(d.get('children',[]))
        visit(j['blockdevices'])
    except (OSError,ValueError,subprocess.SubprocessError): pass
    for p in ['/']+list(map(str,Path('/media').glob('veracrypt*')))+list(map(str,(Path('/media')/os.environ.get('USER','')).glob('*'))):
        if p not in seen and os.path.ismount(p): out.append((p,p)); seen.add(p)
    return out

class App:
    def __init__(self,r):
        self.r=r; r.title('Sitrayas Disk Analyzer 2.0'); r.geometry('1250x790'); r.minsize(850,550)
        self.root=None; self.busy=False; self.q=queue.Queue(); self.cancel=threading.Event(); self.nodes={}; self.dups={}; self.groups=[]; self.sort='size'; self.reverse=True
        style=ttk.Style(); style.theme_use('clam'); style.configure('Treeview',rowheight=28); style.configure('TButton',padding=6); style.configure('Treeview.Heading',font=('Sans',10,'bold')); style.configure('TNotebook.Tab',padding=(15,8))
        h=tk.Frame(r,bg='#17334b',padx=20,pady=15); h.pack(fill='x'); tk.Label(h,text='SITRAYAS  /  DISK ANALYZER  2.0',bg='#17334b',fg='white',font=('Sans',19,'bold')).pack(anchor='w'); tk.Label(h,text='Almacenamiento  ·  Duplicados  ·  Historial',bg='#17334b',fg='#c5d8e7').pack(anchor='w')
        bar=ttk.Frame(r,padding=8); bar.pack(fill='x'); self.drive=ttk.Combobox(bar,state='readonly',width=58); self.drive.pack(side='left',fill='x',expand=True); self.drive.bind('<<ComboboxSelected>>',self.pick); ttk.Button(bar,text='Actualizar discos',command=self.refresh).pack(side='left',padx=5); ttk.Button(bar,text='Elegir carpeta',command=self.choose).pack(side='left')
        bar=ttk.Frame(r,padding=8); bar.pack(fill='x'); self.path=tk.StringVar(value=str(Path.home())); ttk.Entry(bar,textvariable=self.path).pack(side='left',fill='x',expand=True); self.go=ttk.Button(bar,text='Analizar',command=self.start); self.go.pack(side='left',padx=5); self.stop=ttk.Button(bar,text='Detener',command=self.cancel.set,state='disabled'); self.stop.pack(side='left'); ttk.Button(bar,text='Exportar',command=self.export_ui).pack(side='left',padx=5)
        self.info=tk.StringVar(value='Selecciona una unidad o carpeta.'); ttk.Label(r,textvariable=self.info,padding=8).pack(fill='x'); self.progress=ttk.Progressbar(r,mode='indeterminate'); self.progress.pack(fill='x',padx=8)
        self.tabs=ttk.Notebook(r); self.tabs.pack(fill='both',expand=True,padx=8,pady=8)
        a=ttk.Frame(self.tabs); self.tabs.add(a,text='Análisis'); pane=ttk.Panedwindow(a,orient='vertical'); pane.pack(fill='both',expand=True); top=ttk.Frame(pane); pane.add(top,weight=4); self.tree=self.table(top,('size','allocated','percent','files'),('Tamaño','En disco','% total','Archivos'),tree=True); self.tree.bind('<<TreeviewOpen>>',lambda e:self.populate(self.tree.focus())); self.tree.bind('<<TreeviewSelect>>',self.draw)
        for c in ('#0','size','allocated','percent','files'): self.tree.heading(c,command=lambda c=c:self.resort(c))
        low=ttk.Frame(pane); pane.add(low,weight=1); self.canvas=tk.Canvas(low,bg='#eef3f6',height=110,highlightthickness=0); self.canvas.pack(fill='both',expand=True); self.canvas.bind('<Configure>',self.draw)
        a=ttk.Frame(self.tabs); self.tabs.add(a,text='Archivos grandes'); b=ttk.Frame(a,padding=8); b.pack(fill='x'); self.minmb=tk.StringVar(value='100'); self.filter=tk.StringVar(); ttk.Label(b,text='Mínimo MiB:').pack(side='left'); ttk.Entry(b,textvariable=self.minmb,width=9).pack(side='left'); ttk.Label(b,text='Nombre o extensión:').pack(side='left',padx=8); ttk.Entry(b,textvariable=self.filter).pack(side='left'); ttk.Button(b,text='Filtrar (máx. 2000)',command=self.large).pack(side='left',padx=8); self.big=self.table(a,('path','size'),('Ruta','Tamaño'),wide=True)
        a=ttk.Frame(self.tabs); self.tabs.add(a,text='Duplicados'); b=ttk.Frame(a,padding=8); b.pack(fill='x'); ttk.Button(b,text='Buscar SHA-256',command=self.finddups).pack(side='left'); ttk.Button(b,text='Enviar selección a papelera',command=self.trash).pack(side='left',padx=8); ttk.Label(b,text='Selecciona copias; se conserva al menos una por grupo.').pack(side='left'); self.dup=self.table(a,('group','path','size'),('Grupo','Ruta','Tamaño'),wide=True); self.dup.configure(selectmode='extended')
        a=ttk.Frame(self.tabs); self.tabs.add(a,text='Historial'); b=ttk.Frame(a,padding=8); b.pack(fill='x'); ttk.Button(b,text='Actualizar historial',command=self.history).pack(side='left'); ttk.Label(b,text='Comparación con el análisis anterior de la misma ruta.').pack(side='left',padx=8); self.hist=self.table(a,('date','path','size','change','errors'),('Fecha','Ruta','Tamaño','Variación','Errores'),wide=True)
        ttk.Label(r,text='No cruza a otros sistemas de archivos. Los enlaces simbólicos se omiten. Los resultados pueden cambiar mientras se analiza.').pack(anchor='w',padx=8,pady=5); self.refresh(); self.history(); r.after(100,self.poll)
    def table(self,parent,cols,labels,tree=False,wide=False):
        frame=ttk.Frame(parent); frame.pack(fill='both',expand=True); t=ttk.Treeview(frame,columns=cols,show='tree headings' if tree else 'headings'); t.heading('#0',text='Nombre'); t.column('#0',width=380)
        for c,l in zip(cols,labels): t.heading(c,text=l); t.column(c,width=570 if wide and c=='path' else 130,stretch=c=='path')
        sy=ttk.Scrollbar(frame,command=t.yview); sx=ttk.Scrollbar(frame,orient='horizontal',command=t.xview); t.configure(yscrollcommand=sy.set,xscrollcommand=sx.set); sy.pack(side='right',fill='y'); sx.pack(side='bottom',fill='x'); t.pack(fill='both',expand=True); return t
    def refresh(self):
        self.mounts=mounts(); self.drive['values']=[x[0] for x in self.mounts]
        if self.mounts:self.drive.current(0)
    def pick(self,e=None):
        i=self.drive.current()
        if i>=0:
            p=self.mounts[i][1]; self.path.set(p)
            try:
                u=shutil.disk_usage(p); self.info.set(f'{p} · Total {fmt(u.total)} · Libre {fmt(u.free)} · Usado {fmt(u.used)}')
            except OSError: pass
    def choose(self):
        p=filedialog.askdirectory(initialdir=self.path.get())
        if p:self.path.set(p)
    def job(self,fn):
        if self.busy:return
        self.busy=True; self.cancel.clear(); self.go.configure(state='disabled'); self.stop.configure(state='normal'); self.progress.start(12)
        def run():
            try:self.q.put(('result',fn()))
            except Exception as e:self.q.put(('error',str(e)))
        threading.Thread(target=run,daemon=True).start()
    def start(self):
        if self.busy:return
        p=os.path.realpath(os.path.expanduser(self.path.get()))
        if not os.path.isdir(p):messagebox.showerror('Error','Ruta inválida o no montada');return
        self.root=None; self.groups=[]; self.dups.clear()
        for t in (self.tree,self.big,self.dup):t.delete(*t.get_children())
        self.canvas.delete('all'); self.info.set('Analizando…')
        def work():
            n=scan(p,self.cancel,lambda c:self.q.put(('progress',f'Analizando {c:,} archivos…')))
            if n:snapshot(n)
            return ('scan',n)
        self.job(work)
    def poll(self):
        try:
            while True:
                k,d=self.q.get_nowait()
                if k=='progress':self.info.set(d);continue
                self.busy=False;self.progress.stop();self.go.configure(state='normal');self.stop.configure(state='disabled')
                if k=='error':self.info.set('Error');messagebox.showerror('Error',d);continue
                kind,val=d
                if val is None:self.info.set('Operación cancelada');continue
                if kind=='scan':self.root=val;self.render();self.history();self.info.set(f'{fmt(val.size)} · {val.files:,} archivos · {val.errors} errores · {val.path}')
                elif kind=='dups':self.groups,errors=val;self.showdups();self.info.set(f'{len(self.groups)} grupos · {fmt(sum(g[0].size*(len(g)-1) for g in self.groups))} redundantes (estimación) · {errors} errores')
                else:self.info.set('Exportación terminada: '+str(val))
        except queue.Empty:pass
        finally:self.r.after(100,self.poll)
    def insert(self,parent,n):
        i=self.tree.insert(parent,'end',text=os.path.basename(n.path) or n.path,values=(fmt(n.size),fmt(n.allocated),f'{100*n.size/max(1,self.root.size):.1f}%',n.files));self.nodes[i]=n
        if n.children:self.tree.insert(i,'end',text='…')
        return i
    def populate(self,i):
        if i not in self.nodes:return
        kids=self.tree.get_children(i)
        if len(kids)==1 and kids[0] not in self.nodes:
            self.tree.delete(kids[0]); n=self.nodes[i]
            for c in sorted(n.children,key=lambda x:x.path.casefold() if self.sort=='#0' else getattr(x,'size' if self.sort=='percent' else self.sort),reverse=self.reverse):self.insert(i,c)
    def render(self):
        self.tree.delete(*self.tree.get_children());self.nodes.clear(); i=self.insert('',self.root);self.populate(i);self.tree.item(i,open=True);self.tree.selection_set(i);self.draw()
    def resort(self,c):
        self.reverse=not self.reverse if c==self.sort else c!='#0';self.sort=c
        if self.root:self.render()
    def draw(self,e=None):
        self.canvas.delete('all'); sel=self.tree.selection();n=self.nodes.get(sel[0]) if sel else self.root
        if not n:return
        w=max(1,self.canvas.winfo_width()-16);h=max(20,self.canvas.winfo_height()-20); x=8; children=sorted(n.children,key=lambda z:z.size,reverse=True); parts=[(os.path.basename(c.path),c.size) for c in children[:8]]; rest=sum(c.size for c in children[8:]);
        if rest:parts.append(('Otros',rest))
        if not parts:parts=[(os.path.basename(n.path),n.size)]
        for j,(name,size) in enumerate(parts):
            dx=w*size/max(1,n.size);self.canvas.create_rectangle(x,8,x+dx,h,fill=['#2378a5','#478e78','#bc8044','#8068a8'][j%4],outline='white')
            if dx>70:self.canvas.create_text(x+dx/2,h/2,text=name[:int(dx/8)]+'\n'+fmt(size),fill='white',width=max(1,dx-8))
            x+=dx
    def large(self):
        if not self.root or self.busy:return
        try: minimum=max(0,float(self.minmb.get()))*1048576
        except ValueError:messagebox.showerror('Error','Mínimo inválido');return
        q=self.filter.get().casefold(); self.big.delete(*self.big.get_children())
        for n in heapq.nlargest(2000,(n for n in walk(self.root) if not n.folder and n.size>=minimum and q in os.path.basename(n.path).casefold()),key=lambda n:n.size):self.big.insert('','end',values=(n.path,fmt(n.size)))
    def finddups(self):
        if not self.root or self.busy:return
        self.info.set('Calculando hashes…');self.job(lambda:('dups',duplicates(self.root,self.cancel,lambda c:self.q.put(('progress',f'Verificando {c} archivos…')))))
    def showdups(self):
        self.dup.delete(*self.dup.get_children());self.dups.clear()
        for j,g in enumerate(self.groups):
            for n in g:
                i=self.dup.insert('','end',values=(j+1,n.path,fmt(n.size))); self.dups[i]=(j,n)
    def trash(self):
        if self.busy:return
        selected=[self.dups[i] for i in self.dup.selection() if i in self.dups]
        if not selected:return
        chosen={n.path for _,n in selected}; keep={}
        for j,n in selected:
            candidates=[x for x in self.groups[j] if x.path not in chosen]
            if not candidates:messagebox.showerror('Protección','Conserva una copia sin seleccionar en cada grupo.');return
            keep[j]=candidates[0]
        if not messagebox.askyesno('Confirmar',f'Enviar {len(selected)} archivos a la papelera? No se borrarán permanentemente.'):return
        errors=[]; moved=0
        for j,n in selected:
            try:
                k=keep[j]; c=threading.Event()
                if digest(n,c)!=digest(k,c):raise OSError('Contenido diferente')
                if signature(os.lstat(n.path))!=n.sig or signature(os.lstat(k.path))!=k.sig:raise OSError('Archivo cambiado')
                subprocess.run(['gio','trash','--',n.path],check=True,capture_output=True);moved+=1
            except (OSError,subprocess.SubprocessError) as e:errors.append(f'{n.path}: {e}')
        self.root=None;self.groups=[];self.dups.clear()
        for t in (self.tree,self.big,self.dup):t.delete(*t.get_children())
        self.canvas.delete('all');self.info.set(f'{moved} archivos enviados a papelera. Analiza nuevamente.');messagebox.showinfo('Resultado',f'{moved} enviados; {len(errors)} fallos.\n'+'\n'.join(errors[:5]))
    def history(self):
        self.hist.delete(*self.hist.get_children()); prev={}; entries=[]
        with db() as c:
            for date,p,size,alloc,files,errors in c.execute('SELECT * FROM history ORDER BY rowid'):
                delta=fmt(size-prev[p]) if p in prev else '—';prev[p]=size;entries.append((date,p,fmt(size),delta,errors))
        for row in reversed(entries):self.hist.insert('','end',values=row)
    def export_ui(self):
        if not self.root or self.busy:return
        win=tk.Toplevel(self.r);win.title('Exportar informe');win.transient(self.r);win.grab_set(); scope=tk.StringVar(value='folders'); ext=tk.StringVar(value='xlsx'); limit=tk.StringVar(value='1000')
        for label,var,opts in [('Contenido',scope,['folders','largest','all']),('Formato',ext,['xlsx','pdf','html','csv'])]:
            ttk.Label(win,text=label,padding=8).pack();ttk.Combobox(win,textvariable=var,values=opts,state='readonly').pack(padx=15)
        ttk.Label(win,text='Límite para archivos grandes').pack();ttk.Entry(win,textvariable=limit).pack()
        def save():
            try:l=max(1,int(limit.get()))
            except ValueError:return
            s=scope.get();e=ext.get();p=filedialog.asksaveasfilename(parent=win,defaultextension='.'+e,filetypes=[(e,'*.'+e)])
            if p:
                win.destroy();self.info.set('Exportando…');self.job(lambda:(export(self.root,p,s,l),'')[1] if False else self.export_job(p,s,l))
        ttk.Button(win,text='Guardar',command=save).pack(pady=12)
    def export_job(self,p,s,l):export(self.root,p,s,l);return ('export',p)

def main():
    a=argparse.ArgumentParser(description='Sitrayas Disk Analyzer 2.0');a.add_argument('--scan',help='Ruta a analizar sin interfaz');a.add_argument('--output',help='Informe .csv/.html/.xlsx/.pdf');a.add_argument('--scope',choices=['all','folders','largest'],default='folders');a.add_argument('--limit',type=int,default=1000);a.add_argument('--no-history',action='store_true');args=a.parse_args()
    if args.scan:
        p=os.path.realpath(os.path.expanduser(args.scan));n=scan(p,threading.Event())
        if not args.no_history:snapshot(n)
        if args.output:export(n,args.output,args.scope,max(1,args.limit))
        print(f'{n.path}: {fmt(n.size)}, {n.files} archivos, {n.errors} errores');return int(n.errors>0)
    r=tk.Tk();App(r);r.mainloop();return 0
if __name__=='__main__':raise SystemExit(main())
