"""Amarta Kado - single-PC cashier. Python 3.11, optional pywin32 for printing."""
import datetime as dt
import hashlib, hmac, json, os, re, sqlite3, sys, textwrap
from pathlib import Path
from excel_export import export_history
import tkinter as tk
from tkinter import ttk, messagebox as msg, simpledialog, filedialog

DEFAULT = dict(store="AMARTA KADO", address="Medan, Sumatera Utara", fee="2000",
               footer="Terima kasih sudah bertransaksi!", width="75",
               services="Pulsa, PLN, PDAM, Dompet Digital, E-Money",
               payments="Cash, QRIS BCA, QRIS Maspion, Credit, Debit")

def rp(n):
    return 'Rp ' + f'{n:,}'.replace(',', '.')

def num(s):
    if not re.fullmatch(r'(?:[0-9]{1,14}|[0-9]{1,3}(?:\.[0-9]{3}){1,4})',s.strip()):
        raise ValueError("Gunakan angka bulat, misalnya 50000 atau 50.000.")
    return int(s.replace('.',''))

def calculate(items):
    if not 1 <= len(items) <= 12:
        raise ValueError("Isi 1 sampai 12 layanan.")
    sale = fee = cost = 0
    for kind, desc, c, p, f, q in items:
        if not kind or not desc or min(c,f)<0 or min(p,q)<1:
            raise ValueError("Lengkapi layanan dan deskripsi. Harga jual dan jumlah harus positif.")
        sale += p*q
        fee += f*q
        cost += c*q
    return sale,fee,cost,sale+fee

def order(items,method,cash,cashier,customer,ref,note):
    sale,fee,cost,total = calculate(items)
    paid = num(cash) if method.casefold()=='cash' else total
    if not cashier or not method:
        raise ValueError("Isi kasir dan cara bayar.")
    if paid < total:
        raise ValueError("Uang kurang " + rp(total-paid))
    return dict(items=items,method=method,paid=paid,cashier=cashier,customer=customer,
                ref=ref,note=note,sale=sale,fee=fee,cost=cost,total=total,change=paid-total)

def digest(password,salt):
    return hashlib.pbkdf2_hmac('sha256',password.encode(),bytes.fromhex(salt),600000).hex()

class Ledger:
    def __init__(self,path):
        self.db = sqlite3.connect(path)
        self.db.executescript("""
        CREATE TABLE IF NOT EXISTS settings (id INTEGER PRIMARY KEY, data TEXT);
        CREATE TABLE IF NOT EXISTS sales (id TEXT PRIMARY KEY, stamp TEXT, status TEXT, rev INTEGER, data TEXT);
        CREATE INDEX IF NOT EXISTS dates ON sales(stamp);
        CREATE TABLE IF NOT EXISTS audit (id TEXT, time TEXT, action TEXT, snapshot TEXT);
        """)
        row = self.db.execute('select data from settings where id=1').fetchone()
        self.cfg = json.loads(row[0]) if row else DEFAULT.copy()

    def configure(self,cfg,password=None):
        cfg = cfg.copy()
        if password:
            cfg['salt']=os.urandom(16).hex()
            cfg['hash']=digest(password,cfg['salt'])
        with self.db:
            self.db.execute('insert or replace into settings values(1,?)',(json.dumps(cfg),))
        self.cfg=cfg

    def verify(self,p):
        return hmac.compare_digest(self.cfg['hash'],digest(p,self.cfg['salt']))

    def save(self,data,old=None,void=False):
        now=dt.datetime.now().isoformat(' ',timespec='seconds')
        with self.db:
            self.db.execute('BEGIN IMMEDIATE')
            if old:
                ident,stamp,rev=old['id'],old['stamp'],old['rev']+1
                if self.db.execute('select status,rev from sales where id=?',(ident,)).fetchone()!=('PAID',rev-1):
                    raise ValueError("Transaksi sudah berubah atau VOID. Muat ulang.")
            else:
                prefix='AKP-'+now[:10].replace('-','')+'-'
                seq=self.db.execute('select count(*) from sales where id like ?',(prefix+'%',)).fetchone()[0]+1
                ident,stamp,rev=prefix+f'{seq:04}',now,1
            record=dict(data,id=ident,stamp=stamp,rev=rev,status='VOID' if void else 'PAID')
            blob=json.dumps(record,ensure_ascii=False)
            self.db.execute('insert or replace into sales values(?,?,?,?,?)',(ident,stamp,record['status'],rev,blob))
            self.db.execute('insert into audit values(?,?,?,?)',(ident,now,'VOID' if void else 'UPDATE' if old else 'CREATE',blob))
        return record

    def between(self,start,end):
        if end < start:
            raise ValueError('Tanggal akhir tidak boleh sebelum tanggal awal.')
        rows = self.db.execute(
            'select data from sales where stamp>=? and stamp<? order by stamp desc,id desc',
            (start.isoformat(),end.isoformat()+'T'))
        return (json.loads(row[0]) for row in rows)

    def day(self,date):
        day = dt.date.fromisoformat(date)
        return list(self.between(day,day))

def report(rows,date):
    paid=[r for r in rows if r['status']=='PAID']
    result=['LAPORAN HARIAN',date,f'PAID {len(paid)}   VOID {len(rows)-len(paid)}']
    sums={k:sum(r[k] for r in paid) for k in ('sale','fee','total','cost')}
    for label,n in zip(['Produk','Admin','Total','Modal Mitra','Laba kotor'],[*sums.values(),sums['total']-sums['cost']]):
        result.append(label+'  '+rp(n))
    methods,services={},{}
    for r in paid:
        m=r['method']
        methods[m]=methods.get(m,0)+r['total']
        for k,_,_,p,f,q in r['items']:
            services[k]=services.get(k,0)+(p+f)*q
    for title,group in [('PEMBAYARAN',methods),('LAYANAN + ADMIN',services)]:
        result+=['',title]+[k+'  '+rp(v) for k,v in group.items()]
    return '\n'.join(result)

def receipt(r,cfg,copy=False):
    if r['status']!='PAID':
        raise ValueError("Struk VOID tidak berlaku.")
    out=[cfg['store'],cfg['address'],'BUKTI TRANSAKSI DIGITAL']
    if copy: out.append('SALINAN / REPRINT')
    out += [r['id'],r['stamp'],'Kasir '+r['cashier'],r['method'],'Pelanggan '+(r['customer'] or '-'),'']
    for k,d,_,p,f,q in r['items']:
        out += [k+' - '+d,f'{q} x {rp(p)} + admin {rp(f*q)}',rp((p+f)*q)]
    out+=['','Produk '+rp(r['sale']),'Admin '+rp(r['fee']),'TOTAL '+rp(r['total']),
          'Diterima '+rp(r['paid']),'Kembali '+rp(r['change']),'',cfg['footer']]
    return '\n'.join(out)

def print_text(body,width):
    import win32ui,win32print
    printer=win32print.GetDefaultPrinter()
    if not msg.askyesno('Cetak',f'Cetak {width} mm ke {printer}?'): return
    dc=win32ui.CreateDC()
    dc.CreatePrinterDC(printer)
    try:
        pixels=min(dc.GetDeviceCaps(8),int((int(width)-6)*dc.GetDeviceCaps(88)/25.4))
        font=win32ui.CreateFont(dict(name='Consolas',height=-int(dc.GetDeviceCaps(90)*9/72)))
        dc.SelectObject(font)
        cw,ch=dc.GetTextExtent('M')
        step=ch+max(1,ch//6)
        dc.StartDoc('Amarta PPOB')
        dc.StartPage()
        y=0
        for line in body.splitlines():
            for part in textwrap.wrap(line,max(1,pixels//cw-1)) or ['']:
                if y+step>dc.GetDeviceCaps(10):
                    dc.EndPage()
                    dc.StartPage()
                    dc.SelectObject(font)
                    y=0
                dc.TextOut(0,y,part)
                y+=step
        dc.EndPage()
        dc.EndDoc()
    finally:
        dc.DeleteDC()

def button(parent,label,fn):
    ttk.Button(parent,text=label,command=fn).pack(side='left',padx=3,pady=4)

def bar(parent):
    f=ttk.Frame(parent)
    f.pack(fill='x',pady=2)
    return f

def choices(s):
    return list(dict.fromkeys(x.strip() for x in s.split(',') if x.strip()))

class App:
    def __init__(self,root,db):
        self.root,self.ledger=root,db
        root.title('Amarta Kado | Kasir PPOB')
        root.report_callback_exception=lambda typ,e,tb: msg.showerror('Periksa kembali',str(e))
        style=ttk.Style()
        style.theme_use('clam')
        style.configure('.',font=('Segoe UI',10))
        style.configure('TButton',padding=5)
        style.configure('Treeview',rowheight=26)
        tk.Label(root,text='  AMARTA KADO    /    PPOB',bg='#123448',fg='white',
                 anchor='w',font=('Segoe UI',14,'bold'),pady=7).pack(fill='x')
        tabs=self.tabs=ttk.Notebook(root)
        tabs.pack(fill='both',expand=True,padx=10,pady=6)
        sale=self.sale=ttk.Frame(tabs,padding=6)
        hist=self.hist=ttk.Frame(tabs,padding=6)
        tabs.add(sale,text='   Kasir   ')
        tabs.add(hist,text='   Riwayat & laporan   ')
        self.banner=tk.StringVar()
        top=bar(sale)
        button(top,'Transaksi baru',self.reset)
        button(top,'Pengaturan',self.settings)
        button(top,'Backup',self.backup)
        ttk.Label(top,textvariable=self.banner,foreground='#04675e').pack(side='left',padx=8)
        self.fields=[]
        info=bar(sale)
        for label in ['Kasir','Pelanggan','Ref Mitra / HP','Catatan']:
            ttk.Label(info,text=label).pack(side='left',padx=4)
            v=tk.StringVar()
            self.fields.append(v)
            ttk.Entry(info,textvariable=v,width=14).pack(side='left',expand=True,fill='x')
        grid=bar(sale)
        grid.columnconfigure(1,weight=1)
        for j,title in enumerate(['Layanan','Deskripsi','Mitra','Jual','Admin','Qty','Total']):
            ttk.Label(grid,text=title).grid(row=0,column=j,sticky='w',padx=3)
        self.lines=[]
        self.boxes=[]
        for i in range(1,13):
            vs=[tk.StringVar() for _ in range(7)]
            self.lines.append(vs)
            for j,w in enumerate([16,20,12,12,10,4,15]):
                if j==0:
                    widget=ttk.Combobox(grid,width=w,textvariable=vs[j],state='readonly')
                    self.boxes.append(widget)
                elif j==6:
                    widget=ttk.Label(grid,width=w,textvariable=vs[j],anchor='e')
                else:
                    widget=ttk.Entry(grid,width=w,textvariable=vs[j],justify='left' if j==1 else 'right')
                widget.grid(row=i,column=j,padx=2,pady=1,sticky='ew')
                if j<6: vs[j].trace_add('write',self.refresh)
            ttk.Button(grid,text='X',width=2,command=lambda row=vs:self.clear(row)).grid(row=i,column=7)
        pay=bar(sale)
        self.method,self.cash,self.total=tk.StringVar(),tk.StringVar(),tk.StringVar()
        self.paybox=ttk.Combobox(pay,textvariable=self.method,state='readonly',width=17)
        self.paybox.pack(side='left')
        ttk.Label(pay,text='  Diterima  ').pack(side='left')
        self.money=ttk.Entry(pay,textvariable=self.cash,width=15)
        self.money.pack(side='left')
        for v in [self.method,self.cash]: v.trace_add('write',self.refresh)
        ttk.Label(pay,textvariable=self.total,font=('Segoe UI',13,'bold'),foreground='#00675e').pack(side='right')
        actions=bar(sale)
        self.commit=ttk.Button(actions,command=self.checkout)
        self.commit.pack(side='right',pady=4)
        self.printnow=tk.BooleanVar(value=False)
        ttk.Checkbutton(actions,text='Cetak setelah simpan',variable=self.printnow).pack(side='right',padx=9)
        ttk.Label(actions,text='Pastikan layanan Mitra dan pembayaran sudah berhasil.').pack(side='left')
        nav=bar(hist)
        self.date=tk.StringVar(value=dt.date.today().isoformat())
        ttk.Label(nav,text='Tanggal  ').pack(side='left')
        ttk.Entry(nav,width=12,textvariable=self.date).pack(side='left')
        button(nav,'Tampilkan',self.reload)
        button(nav,'Hari ini',self.today)
        button(nav,'Laporan harian',self.summary)
        button(nav,'Ekspor Excel',self.export_dialog)
        button(nav,'Audit',self.audit)
        bottom=ttk.Frame(hist)
        bottom.pack(side='bottom',fill='x')
        for title,fn in [('Detail',self.detail),('Cetak ulang',self.reprint),('Ubah (admin)',self.edit),('VOID (admin)',self.void)]:
            button(bottom,title,fn)
        cols=['No. struk','Jam','Kasir','Pelanggan','Metode','Total','Status']
        tree=self.tree=ttk.Treeview(hist,columns=cols,show='headings',selectmode='browse')
        for k,w in zip(cols,[170,75,90,130,120,130,70]):
            tree.heading(k,text=k)
            tree.column(k,width=w)
        scroll=ttk.Scrollbar(hist,command=tree.yview)
        scroll.pack(side='right',fill='y')
        tree.configure(yscrollcommand=scroll.set)
        tree.pack(fill='both',expand=True)
        tree.bind('<Double-1>',lambda e:self.detail())
        self.fields[0].set('Kasir')
        self.load()
        self.reload()
        root.protocol('WM_DELETE_WINDOW',lambda:root.destroy() if self.discard() else None)

    def clear(self,row):
        for v,x in zip(row,['','','','',self.ledger.cfg['fee'],'1','']): v.set(x)

    def load(self,r=None):
        self.old=r
        self.banner.set('Mengubah '+r['id'] if r else 'Transaksi baru')
        self.commit.configure(text='Simpan perubahan (admin)' if r else 'Simpan transaksi')
        for box,row in zip(self.boxes,self.lines):
            box.configure(values=choices(self.ledger.cfg['services']))
            self.clear(row)
        self.paybox.configure(values=choices(self.ledger.cfg['payments']))
        self.method.set(r['method'] if r else 'Cash')
        self.cash.set(r['paid'] if r else '')
        for v,key in zip(self.fields,['cashier','customer','ref','note']):
            if r or key!='cashier': v.set(r[key] if r else '')
        if r:
            for row,item in zip(self.lines,r['items']):
                for v,x in zip(row,item): v.set(x)
        self.tabs.select(self.sale)

    def items(self):
        data=[]
        for i,row in enumerate(self.lines,1):
            k,d,c,p,f,q=[v.get().strip() for v in row[:6]]
            if any([k,d,c,p]) or f!=self.ledger.cfg['fee'] or q!='1':
                try:
                    item=[k,d,num(c),num(p),num(f),num(q)]
                    row[6].set(rp(calculate([item])[3]))
                    data.append(item)
                except ValueError as e:
                    row[6].set('Periksa')
                    raise ValueError(f'Baris {i} - {e}')
            else: row[6].set('')
        return data

    def refresh(self,*args):
        if not hasattr(self,'money'): return
        cash=self.method.get()=='Cash'
        self.money.configure(state='normal' if cash else 'disabled')
        try:
            total=sum((p+f)*q for _,_,_,p,f,q in self.items())
            diff=num(self.cash.get() or '0')-total if cash else 0
            self.total.set('Total '+rp(total)+('    Kurang ' if diff<0 else '    Kembali ')+rp(abs(diff)))
        except ValueError:
            self.total.set('Lengkapi input')

    def discard(self):
        dirty=self.old or self.cash.get() or any(v.get() for v in self.fields[1:]) or any(v.get() for row in self.lines for v in row[:4])
        return not dirty or msg.askyesno('Kasir','Buang input yang belum disimpan?')

    def reset(self):
        if self.discard(): self.load()

    def checkout(self):
        data=order(self.items(),self.method.get(),self.cash.get(),*[v.get().strip() for v in self.fields])
        if self.old and not self.admin(): return
        if not msg.askyesno('Konfirmasi',f"{data['method']}   {rp(data['total'])}\nKembali   {rp(data['change'])}\n\nMitra dan pembayaran sudah berhasil?"): return
        copy=bool(self.old)
        r=self.ledger.save(data,self.old)
        self.load()
        self.banner.set(f"{r['id']} tersimpan   |   Kembali {rp(r['change'])}")
        self.date.set(r['stamp'][:10])
        self.reload()
        if self.printnow.get(): self.printout(receipt(r,self.ledger.cfg,copy))

    def printout(self,body):
        try: print_text(body,self.ledger.cfg['width'])
        except Exception as e: msg.showerror('Cetak gagal',f'{e}\nPeriksa riwayat untuk cetak ulang. Jangan ulangi transaksi.')

    def today(self):
        self.date.set(dt.date.today().isoformat())
        self.reload()

    def reload(self):
        rows=self.ledger.day(self.date.get())
        self.rows={r['id']:r for r in rows}
        self.tree.delete(*self.tree.get_children())
        for k,r in self.rows.items():
            self.tree.insert('','end',iid=k,values=(k,r['stamp'][11:],r['cashier'],r['customer'],r['method'],rp(r['total']),r['status']))

    def selected(self,paid=True):
        sel=self.tree.selection()
        if not sel: raise ValueError('Pilih satu transaksi.')
        r=self.rows[sel[0]]
        if paid and r['status']!='PAID': raise ValueError('Transaksi sudah VOID.')
        return r

    def popup(self,title,body,printable=False):
        win=tk.Toplevel(self.root)
        win.title(title)
        if printable: button(bar(win),'Cetak',lambda:self.printout(body))
        box=tk.Text(win,width=65,height=25,wrap='word',padx=12,pady=10)
        box.pack(expand=True,fill='both')
        box.insert('end',body)
        box.configure(state='disabled')
        win.grab_set()

    def export_dialog(self):
        try:
            initial = dt.date.fromisoformat(self.date.get())
        except ValueError:
            initial = dt.date.today()
        win = tk.Toplevel(self.root)
        win.title('Ekspor riwayat ke Excel')
        win.resizable(False,False)
        win.transient(self.root)
        win.grab_set()
        body = ttk.Frame(win,padding=16)
        body.pack()
        months = 'Jan Feb Mar Apr Mei Jun Jul Agu Sep Okt Nov Des'.split()
        dates = []
        for title in ('Tanggal awal','Tanggal akhir'):
            line = bar(body)
            ttk.Label(line,text=title,width=16).pack(side='left')
            fields = []
            for values,idx,width in [(range(1,32),initial.day-1,4),(months,initial.month-1,6),
                                     (range(min(2000,initial.year),max(initial.year,dt.date.today().year)+11),
                                      initial.year-min(2000,initial.year),7)]:
                field = ttk.Combobox(line,values=list(values),width=width,state='readonly')
                field.current(idx)
                field.pack(side='left',padx=3)
                fields.append(field)
            dates.append(fields)
        ttk.Label(body,text='Kedua tanggal termasuk dalam laporan.').pack(anchor='w',pady=8)

        def save_excel():
            try:
                start,end = [dt.date(int(y.get()),m.current()+1,int(d.get())) for d,m,y in dates]
            except ValueError:
                msg.showerror('Tanggal tidak valid','Periksa jumlah hari pada bulan yang dipilih.',parent=win)
                return
            if end < start:
                msg.showerror('Rentang tidak valid','Tanggal akhir harus sama atau setelah tanggal awal.',parent=win)
                return
            import itertools
            rows = self.ledger.between(start,end)
            first = next(rows,None)
            if first is None:
                msg.showinfo('Riwayat','Tidak ada transaksi pada periode ini.',parent=win)
                return
            path = filedialog.asksaveasfilename(parent=win,defaultextension='.xlsx',
                    filetypes=[('Excel','*.xlsx')],initialfile=f'Riwayat_{start}_{end}.xlsx')
            if not path: return
            win.configure(cursor='watch')
            win.update_idletasks()
            try:
                count = export_history(path,itertools.chain([first],rows),start,end)
            except (ValueError,OSError) as exc:
                msg.showerror('Ekspor gagal',f'Periksa lokasi dan tutup file jika terbuka di Excel.\n{exc}',parent=win)
                return
            finally:
                win.configure(cursor='')
            win.destroy()
            msg.showinfo('Ekspor selesai',f'{count} transaksi tersimpan.\n{path}')

        actions = bar(body)
        button(actions,'Simpan Excel',save_excel)
        button(actions,'Batal',win.destroy)
        win.bind('<Escape>',lambda event:win.destroy())

    def summary(self):
        self.reload()
        self.popup('Laporan',report(self.rows.values(),self.date.get()),True)

    def detail(self):
        r=self.selected(False)
        self.popup(r['id'],self.describe(r))

    def describe(self,r):
        lines=[r['id']+'   '+r['status'],r['stamp']+'   '+r['cashier']+'   '+r['method'],r['customer'],r['ref'],r['note']]
        for k,d,c,p,f,q in r['items']:
            lines += [f'{k}  {d}  x{q}',f'Mitra {rp(c)}   Jual {rp(p)}   Admin {rp(f)}']
        return '\n'.join(lines+[f"Total {rp(r['total'])}   Laba kotor {rp(r['total']-r['cost'])}",f"Diterima {rp(r['paid'])}   Kembali {rp(r['change'])}"])

    def audit(self):
        r=self.selected(False)
        if self.admin():
            entries=self.ledger.db.execute('select time,action,snapshot from audit where id=? order by rowid desc',(r['id'],))
            self.popup('Audit','\n\n'.join(t+'   '+a+'\n'+self.describe(json.loads(s)) for t,a,s in entries))

    def reprint(self):
        self.popup('Salinan',receipt(self.selected(),self.ledger.cfg,True),True)

    def edit(self):
        r=self.selected()
        if self.discard(): self.load(r)

    def void(self):
        r=self.selected()
        if self.admin() and msg.askyesno('VOID',f"Batalkan {r['id']} sebesar {rp(r['total'])}?\nPembatalan hanya di kasir lokal."):
            self.ledger.save(r,r,True)
            self.reload()

    def admin(self):
        p=simpledialog.askstring('Admin','Kata sandi admin',show='*')
        if p is None: return False
        if self.ledger.verify(p): return True
        msg.showerror('Admin','Kata sandi salah.')
        return False

    def password(self):
        p=simpledialog.askstring('Admin','Buat kata sandi admin (minimal 8 karakter)',show='*')
        if p is None: return None
        if len(p)>=8 and p==simpledialog.askstring('Admin','Ulangi kata sandi',show='*'): return p
        msg.showerror('Admin','Terlalu pendek atau tidak sama.')
        return None

    def settings(self):
        if not self.admin() or not self.discard(): return
        self.load()
        win=tk.Toplevel(self.root)
        win.title('Pengaturan')
        win.grab_set()
        fields={}
        for key,label in zip(DEFAULT,['Toko','Alamat','Admin per unit','Footer','Kertas (57 / 75)','Layanan (pisahkan koma)','Pembayaran (pisahkan koma)']):
            f=bar(win)
            ttk.Label(f,text=label,width=28).pack(side='left')
            fields[key]=tk.StringVar(value=self.ledger.cfg[key])
            ttk.Entry(f,textvariable=fields[key],width=50).pack(side='left')
        def save():
            cfg=dict(self.ledger.cfg,**{k:v.get().strip() for k,v in fields.items()})
            cfg['fee']=str(num(cfg['fee']))
            if not cfg['store'] or not choices(cfg['services']) or cfg['width'] not in ('57','75') or 'Cash' not in choices(cfg['payments']):
                raise ValueError('Periksa toko, layanan, kertas serta pembayaran Cash.')
            self.ledger.configure(cfg)
            win.destroy()
            self.load()
        def change():
            p=self.password()
            if p:
                self.ledger.configure(self.ledger.cfg,p)
                msg.showinfo('Admin','Kata sandi diubah.')
        f=bar(win)
        button(f,'Simpan',save)
        button(f,'Ganti kata sandi',change)

    def backup(self):
        if not self.admin(): return
        path=filedialog.asksaveasfilename(initialfile=dt.datetime.now().strftime('Amarta-%Y%m%d-%H%M%S.sqlite'),defaultextension='.sqlite')
        if path:
            with open(path,'xb'): pass
            target=sqlite3.connect(path)
            try: self.ledger.db.backup(target)
            finally: target.close()
            msg.showinfo('Backup','Backup selesai.')

if __name__=='__main__':
    root=tk.Tk()
    root.withdraw()
    test='--smoke-test' in sys.argv
    folder=Path(os.environ['LOCALAPPDATA'])/'AmartaPPOB'
    if not test: folder.mkdir(exist_ok=True)
    ledger=Ledger(':memory:' if test else folder/'kasir.sqlite')
    app=App(root,ledger)
    if test:
        if '--test-export' in sys.argv:
            import tempfile
            with tempfile.TemporaryDirectory() as folder_test:
                sample = order([['Pulsa','Uji',100,200,0,1]],'Cash','200','Uji','','','')
                saved = ledger.save(sample)
                today = dt.date.fromisoformat(saved['stamp'][:10])
                export_history(Path(folder_test)/'sample.xlsx',[saved],today,today)
            sys.exit(0)
        root.update_idletasks()
        import time
        time.sleep(4)
    else:
        while 'hash' not in ledger.cfg:
            password=app.password()
            if password is None:
                if msg.askyesno('Admin','Keluar tanpa membuat kata sandi?'): sys.exit()
            else: ledger.configure(ledger.cfg,password)
        root.deiconify()
        root.state('zoomed')
        root.mainloop()
