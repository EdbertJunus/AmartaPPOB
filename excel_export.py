"""Export a snapshot of cashier history without modifying the database."""
import datetime as dt
import os
from pathlib import Path
import tempfile
import zipfile


def export_history(path, records, start, end):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    path = Path(path)
    if path.suffix.lower() != '.xlsx':
        raise ValueError('Gunakan ekstensi .xlsx.')
    wb = Workbook(write_only=True)
    period = f'{start:%d/%m/%Y} - {end:%d/%m/%Y}'
    colors = ['123448', '06776B', '244F66']
    fills = [PatternFill('solid', fgColor=c) for c in colors + ['FFFFFF','EDF5F6','FCE9E7']]
    fonts = [Font(name='Calibri', size=size, bold=bold, color=color)
             for size,bold,color in [(14,True,'FFFFFF'),(11,False,'FFFFFF'),
                                     (11,True,'FFFFFF'),(11,False,'17384A'),(11,True,'A22A24')]]
    money = '#,##0;[Red](#,##0);0'
    formats = {'D':'dd mmm yyyy','T':'hh:mm:ss','M':money}
    align = Alignment(vertical='center')

    def append(sheet, values, style, kinds=''):
        cells = []
        for i,value in enumerate(values):
            cell = WriteOnlyCell(sheet, value=value)
            if isinstance(value,str):
                cell.data_type = 's'  # Preserve phone numbers and literal formula-like input.
            cell.fill = fills[style]
            cell.font = fonts[min(style,3) if style != 5 else 4]
            cell.alignment = align
            if i < len(kinds) and kinds[i] in formats:
                cell.number_format = formats[kinds[i]]
            cells.append(cell)
        sheet.append(cells)

    def table(name, labels, widths, note, tab):
        sheet = wb.create_sheet(name)
        sheet.sheet_properties.tabColor = colors[tab]
        sheet.sheet_view.showGridLines = False
        sheet.freeze_panes = 'B4'
        for i,width in enumerate(widths,1):
            sheet.column_dimensions[get_column_letter(i)].width = width
        for i,height in enumerate([27,22,24],1):
            sheet.row_dimensions[i].height = height
        for i,title in enumerate(['AMARTA KADO    /    '+name.upper()+'    /    '+period,note]):
            sheet.merged_cells.add(f'A{i+1}:{get_column_letter(len(widths))}{i+1}')
            append(sheet,[title],i)
        append(sheet,labels,2)
        return sheet

    summary = table('Ringkasan',['Tanggal','PAID','VOID','Produk (Rp)','Admin (Rp)','Total (Rp)','Mitra (Rp)','Laba kotor (Rp)'],
                    [19,11,11,19,18,20,20,21],
                    'Nilai rupiah hanya dari transaksi PAID. Hari tanpa transaksi tidak ditampilkan.',1)
    note = 'Baris merah adalah VOID. Filter Status ke PAID sebelum menjumlahkan nilai transaksi.'
    base = ['No. struk','Tanggal','Jam','Status','Kasir','Pelanggan','Metode']
    widths = [24,17,13,12,18,26,21]
    history = table('Riwayat',base+['Produk (Rp)','Admin (Rp)','Total (Rp)','Diterima (Rp)','Kembali (Rp)',
                    'Mitra (Rp)','Laba kotor (Rp)','Ref Mitra / HP','Catatan','Revisi'],
                    widths+[18,17,19,19,17,18,20,26,38,10],note,0)
    details = table('Detail item',base+['Layanan','Deskripsi','Qty','Mitra/unit (Rp)','Jual/unit (Rp)',
                    'Admin/unit (Rp)','Total (Rp)','Laba kotor (Rp)'],
                    widths+[22,36,10,19,19,19,19,21],note,2)
    days = {}
    count = lines = 0
    for r in records:
        stamp = dt.datetime.fromisoformat(r['stamp'])
        day = stamp.date()
        paid = r['status']=='PAID'
        sums = days.setdefault(day,[0]*7)
        sums[0 if paid else 1] += 1
        profit = r['total']-r['cost']
        if paid:
            for j,amt in enumerate([r['sale'],r['fee'],r['total'],r['cost'],profit],2):
                sums[j] += amt
        common = [r['id'],day,stamp.time(),r['status'],r['cashier'],r['customer'],r['method']]
        append(history,common+[r['sale'],r['fee'],r['total'],r['paid'],r['change'],r['cost'],
                               profit,r['ref'],r['note'],r['rev']],3+count%2 if paid else 5,'-DT----MMMMMMM')
        count += 1
        for kind,desc,cost,price,fee,qty in r['items']:
            append(details,common+[kind,desc,qty,cost,price,fee,(price+fee)*qty,(price+fee-cost)*qty],
                   3+lines%2 if paid else 5,'-DT-------MMMMM')
            lines += 1
    for i,day in enumerate(sorted(days)):
        append(summary,[day]+days[day],3+i%2,'D--MMMMM')
    append(summary,['Total periode']+[sum(col) for col in zip(*days.values())],1,'---MMMMM')
    history.auto_filter.ref = f'A3:Q{count+3}'
    details.auto_filter.ref = f'A3:O{lines+3}'
    with tempfile.NamedTemporaryFile(dir=path.parent,suffix='.xlsx',delete=False) as tmp:
        temp = Path(tmp.name)
    try:
        wb.save(temp)
        with zipfile.ZipFile(temp) as archive:
            if archive.testzip() is not None:
                raise OSError('File Excel gagal diverifikasi.')
        os.replace(temp,path)
    finally:
        temp.unlink(missing_ok=True)
    return count
