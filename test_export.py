"""Check inclusive dates and the real Tk export dialog against disposable data."""
import datetime as dt
import json
from pathlib import Path
import tempfile
import tkinter as tk
from tkinter import ttk
from unittest.mock import patch
from openpyxl import load_workbook
from kasir import App, Ledger, order


def descendants(w):
    for child in w.winfo_children():
        yield child
        yield from descendants(child)


def check():
    root = tk.Tk()
    root.withdraw()
    db = Ledger(':memory:')
    app = App(root,db)
    for i,stamp in enumerate(['16 23:59:59','17 00:00:00','20 00:00:00','20 23:59:59',
                              '21 23:59:59','22 00:00:00']):
        row = order([['Pulsa','=1+1',48750,50000,2000,1],['PLN','Uji',1000,1500,500,2]],
                    'Cash','60000','A','Test','08123','Catatan')
        row.update(id=str(i),stamp='2026-12-'+stamp,rev=1,status='VOID' if i==3 else 'PAID')
        db.db.execute('insert into sales values(?,?,?,?,?)',
                      (row['id'],row['stamp'],row['status'],1,json.dumps(row)))
    db.db.commit()
    app.date.set('2026-12-20')
    assert len(db.day(app.date.get()))==2
    with tempfile.TemporaryDirectory() as td, patch('kasir.msg.showerror') as error, patch('kasir.msg.showinfo') as info:
        path = Path(td)/'history.xlsx'
        with patch('kasir.filedialog.asksaveasfilename',return_value=str(path)) as dialog:
            for start,end,ids in [(20,20,['3','2']),(17,21,['4','3','2','1'])]:
                app.export_dialog()
                win = next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
                inputs = [w for w in descendants(win) if isinstance(w,ttk.Combobox)]
                save = next(w for w in descendants(win) if isinstance(w,ttk.Button) and w['text']=='Simpan Excel')
                assert [w.get() for w in inputs]==['20','Des','2026']*2
                inputs[0].set(start)
                inputs[3].set(end)
                save.invoke()
                assert not error.called,error.call_args
                book = load_workbook(path)
                assert book.sheetnames==['Ringkasan','Riwayat','Detail item']
                summary,hist,items = book.worksheets
                assert [r[0].value for r in list(hist.rows)[3:]]==ids
                assert items.max_row==3+2*len(ids)
                assert items['I4'].data_type=='s' and items['I4'].value=='=1+1'
                assert hist['O4'].value=='08123' and hist['J4'].value==56000
                assert hist['B4'].is_date and hist['C4'].is_date
                assert hist.auto_filter.ref==f'A3:Q{len(ids)+3}'
                totals = list(summary.values)[-1]
                assert totals[1:3]==(len(ids)-1,1)
                assert totals[5]==56000*(len(ids)-1) and totals[7]==5250*(len(ids)-1)
                print(start,end,totals)
                book.close()
            app.export_dialog()
            win = next(w for w in root.winfo_children() if isinstance(w,tk.Toplevel))
            inputs = [w for w in descendants(win) if isinstance(w,ttk.Combobox)]
            save = next(w for w in descendants(win) if isinstance(w,ttk.Button) and w['text']=='Simpan Excel')
            inputs[0].set(21)
            save.invoke()
            assert error.call_count==1
            inputs[0].set(31)
            inputs[1].set('Feb')
            save.invoke()
            assert error.call_count==2
            inputs[1].set('Des')
            inputs[3].set(31)
            save.invoke()
            assert dialog.call_count==2 and 'Tidak ada transaksi' in info.call_args.args[1]
            assert db.db.execute('select count(*) from sales').fetchone()[0]==6
    root.destroy()
    db.db.close()
    print('Export OK')


if __name__=='__main__':
    check()
