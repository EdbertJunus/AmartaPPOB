from kasir import *
from unittest.mock import patch
import tempfile
root=tk.Tk()
root.withdraw()
with tempfile.TemporaryDirectory() as td:
    path=Path(td)/'test.sqlite'
    l=Ledger(path)
    l.configure(DEFAULT,'password')
    assert l.verify('password') and not l.verify('wrong')
    a=App(root,l)
    root.update_idletasks()
    print(root.winfo_reqwidth(),root.winfo_reqheight())
    item=['Pulsa','Pulsa 50.000',48750,50000,2000,1]
    for v,x in zip(a.lines[0],item): v.set(x)
    a.cash.set('55.000')
    with patch.object(msg,'askyesno',return_value=True):
        a.checkout()
    r=next(iter(a.rows.values()))
    assert r['total']==52000 and r['change']==3000 and r['total']-r['cost']==3250
    assert '48.750' not in receipt(r,l.cfg) and 'SALINAN' in receipt(r,l.cfg,True)
    for bad in ['51000','-500','5.5']:
        try: order([item],'Cash',bad,'A','','','')
        except ValueError: pass
        else: raise AssertionError
    for method in ['QRIS BCA','QRIS Maspion','Credit','Debit']:
        b=l.save(order([item,item],method,'','A','','',''))
        assert b['paid']==104000 and not b['change']
    a.load(r)
    assert a.items()==[item]
    u=l.save(order([item[:-1]+[2]],'Cash','110000','B','','',''),r)
    v=l.save(u,u,True)
    for fn in [lambda:l.save(r,r),lambda:receipt(v,l.cfg)]:
        try: fn()
        except ValueError: pass
        else: raise AssertionError
    assert l.db.execute('select count(*) from audit').fetchone()[0]==7
    l.db.close()
    l=Ledger(path)
    out=report(l.day(r['stamp'][:10]),r['stamp'][:10])
    print(out)
    assert 'PAID 4   VOID 1' in out and 'Total  Rp 416.000' in out
    l.db.close()
root.destroy()
print('OK')
