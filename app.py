"""Offline dealership/vendor manager for Windows, Python 3.10+.
Previous Python editions' database is reused in %LOCALAPPDATA%.
"""
import csv
import os
import sqlite3
from pathlib import Path
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

DATA_DIR = Path(os.environ.get('LOCALAPPDATA') or Path.home()) / 'PersonalBusinessRecords'
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / 'records.sqlite3'
FIELDS = {
    'Dealership': [('dealership_name','Dealership Name'),('no','No.'),('date','Date (YYYY-MM-DD)'),
                   ('cod_no','CoD No.'),('rvsf_name','RVSF Name'),('amount','Amount (INR)'),('details','Details')],
    'Vendor': [('vendor_name','Vendor Name'),('no','No.'),('date','Date (YYYY-MM-DD)'),
               ('category','Category'),('vehicle_no','Vehicle No.'),('amount','Amount (INR)'),
               ('paid','Paid Amount (INR)'),('details','Details')]
}
DIGIT_FIELDS = {'no','cod_no','vehicle_no'}
def money(v): return f'Rs. {Decimal(v)/100:,.2f}'
def parse_amount(raw, allow_zero=False):
    try:
        n=Decimal(raw.strip())
        if not n.is_finite() or n<0 or n>100000000 or (n==0 and not allow_zero): raise ValueError
        p=int((n*100).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
        if p==0 and not allow_zero: raise ValueError
        return p
    except (ValueError,InvalidOperation): raise ValueError('Enter a valid positive amount (Paid may be zero).') from None
def check_date(v):
    try:
        d=date.fromisoformat(v.strip())
        if v.strip()!=d.isoformat(): raise ValueError
        return d
    except ValueError: raise ValueError('Enter a date in YYYY-MM-DD format.') from None

class DB:
    def __init__(self):
        self.c=sqlite3.connect(DB_PATH)
        self.c.row_factory=sqlite3.Row
        self.c.execute("""CREATE TABLE IF NOT EXISTS dealership (
            id INTEGER PRIMARY KEY AUTOINCREMENT, dealership_name TEXT NOT NULL,
            no TEXT NOT NULL, date TEXT NOT NULL, cod_no TEXT NOT NULL,
            rvsf_name TEXT NOT NULL, amount INTEGER NOT NULL, details TEXT NOT NULL DEFAULT '')""")
        self.c.execute("""CREATE TABLE IF NOT EXISTS vendor (
            id INTEGER PRIMARY KEY AUTOINCREMENT,vendor_name TEXT NOT NULL,
            no TEXT NOT NULL,date TEXT NOT NULL,category TEXT NOT NULL,
            vehicle_no TEXT NOT NULL,amount INTEGER NOT NULL,paid INTEGER NOT NULL DEFAULT 0,
            details TEXT NOT NULL DEFAULT '')""")
        self.c.commit()
    def rows(self,kind):
        return [dict(r) for r in self.c.execute(f'SELECT * FROM {kind.lower()} ORDER BY date DESC, id DESC')]
    def save(self,kind,record,pk=None):
        table=kind.lower()
        if pk is None:
            self.c.execute(f'INSERT INTO {table} ({",".join(record)}) VALUES ({",".join("?" for _ in record)})',tuple(record.values()))
        else:
            self.c.execute(f'UPDATE {table} SET {",".join(k+"=?" for k in record)} WHERE id=?',(*record.values(),pk))
        self.c.commit()
    def delete(self,kind,pk):
        self.c.execute(f'DELETE FROM {kind.lower()} WHERE id=?',(pk,));self.c.commit()

class Entry(tk.Toplevel):
    def __init__(self,parent,kind,old=None):
        super().__init__(parent)
        self.title(('Edit ' if old else 'New ')+kind+' Entry');self.geometry('500x660')
        self.transient(parent);self.grab_set();self.result=None;self.inputs={}
        shell=ttk.Frame(self,padding=14);shell.pack(fill='both',expand=True)
        canvas=tk.Canvas(shell,highlightthickness=0);canvas.pack(side='left',fill='both',expand=True)
        scrollbar=ttk.Scrollbar(shell,command=canvas.yview);scrollbar.pack(side='right',fill='y')
        canvas.configure(yscrollcommand=scrollbar.set)
        inner=ttk.Frame(canvas);wid=canvas.create_window((0,0),window=inner,anchor='nw')
        inner.bind('<Configure>',lambda _:canvas.configure(scrollregion=canvas.bbox('all')))
        canvas.bind('<Configure>',lambda e:canvas.itemconfig(wid,width=e.width))
        for row,(key,label) in enumerate(FIELDS[kind]):
            ttk.Label(inner,text=label).grid(row=2*row,column=0,sticky='w',pady=(9,2))
            if key=='details':
                ctl=tk.Text(inner,height=4,wrap='word');ctl.insert('1.0',old['details'] if old else '')
                ctl.grid(row=2*row+1,column=0,sticky='ew');self.inputs[key]=ctl
            else:
                initial=str(old[key]) if old else (date.today().isoformat() if key=='date' else '0' if key=='paid' else '')
                if old and key in ('amount','paid'): initial=f'{old[key]/100:.2f}'
                v=tk.StringVar(value=initial)
                kw={}
                if key in DIGIT_FIELDS:
                    kw={'validate':'key','validatecommand':(self.register(lambda val: not val or (val.isascii() and val.isdecimal())),'%P')}
                ttk.Entry(inner,textvariable=v,**kw).grid(row=2*row+1,column=0,sticky='ew')
                self.inputs[key]=v
        inner.columnconfigure(0,weight=1)
        buttons=ttk.Frame(self,padding=10);buttons.pack(fill='x')
        if kind=='Vendor':
            label=ttk.Label(buttons,text='Pending Amount = Amount - Paid Amount');label.pack(anchor='w')
            def update(*_):
                try:
                    amt=parse_amount(self.inputs['amount'].get())
                    paid=parse_amount(self.inputs['paid'].get(),True)
                    label.configure(text='Pending Amount: '+money(amt-paid) if paid<=amt else 'Paid cannot exceed amount')
                except ValueError: label.configure(text='Pending Amount: complete amount fields')
            self.inputs['amount'].trace_add('write',update)
            self.inputs['paid'].trace_add('write',update);update()
        ttk.Button(buttons,text='Cancel',command=self.destroy).pack(side='right',padx=5)
        ttk.Button(buttons,text='Save',command=lambda:self.submit(kind)).pack(side='right')
    def submit(self,kind):
        try:
            record={}
            for key,title in FIELDS[kind]:
                text=(self.inputs[key].get('1.0','end-1c') if key=='details' else self.inputs[key].get()).strip()
                if key!='details' and not text: raise ValueError(title+' is required.')
                if key in DIGIT_FIELDS and not (text.isascii() and text.isdecimal()):raise ValueError(title+' accepts only digits.')
                if key=='date': text=check_date(text).isoformat()
                if key in ('amount','paid'): text=parse_amount(text,key=='paid')
                record[key]=text
            if kind=='Vendor' and record['paid']>record['amount']:raise ValueError('Paid Amount cannot exceed Amount.')
            self.result=record;self.destroy()
        except ValueError as err:messagebox.showerror('Invalid entry',str(err),parent=self)

def write_pdf(title,header,rows,target,notes=()):
    try:
        from reportlab.lib import colors
        from reportlab.lib.pagesizes import landscape,A4
        from reportlab.lib.styles import getSampleStyleSheet
        from reportlab.platypus import SimpleDocTemplate,Paragraph,Table,TableStyle,Spacer
        from xml.sax.saxutils import escape
    except ImportError:raise RuntimeError('Install reportlab: py -m pip install -r requirements.txt') from None
    styles=getSampleStyleSheet();story=[Paragraph(escape(title),styles['Title']),Spacer(1,12)]
    for note in notes:story.extend([Paragraph(escape(str(note)),styles['Normal']),Spacer(1,4)])
    data=[header,*rows]
    usable=landscape(A4)[0]-50
    widths=[usable/len(header)]*len(header)
    table=Table([[Paragraph(escape(str(v)).replace('\n','<br/>'),styles['BodyText']) for v in r] for r in data],colWidths=widths,repeatRows=1)
    table.setStyle(TableStyle([('BACKGROUND',(0,0),(-1,0),colors.HexColor('#dbeafe')),
        ('GRID',(0,0),(-1,-1),.25,colors.gray),('VALIGN',(0,0),(-1,-1),'TOP'),
        ('TOPPADDING',(0,0),(-1,-1),7),('BOTTOMPADDING',(0,0),(-1,-1),7)]))
    story.append(table)
    SimpleDocTemplate(target,pagesize=landscape(A4),leftMargin=25,rightMargin=25).build(story)

def export_excel(filename,dealers,vendors):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font,PatternFill
        from openpyxl.worksheet.table import Table as XTable,TableStyleInfo
        from openpyxl.utils import get_column_letter
    except ImportError:raise RuntimeError('Install openpyxl: py -m pip install -r requirements.txt') from None
    wb=Workbook();summary=wb.active;summary.title='Summary'
    summary.append(['Type','Records','Total Amount (INR)','Paid Amount (INR)','Pending Amount (INR)'])
    for kind,records in [('Dealership',dealers),('Vendor',vendors)]:
        sheet=wb.create_sheet(kind);keys=[k for k,_ in FIELDS[kind]]
        header=['ID']+[title for _,title in FIELDS[kind]]
        if kind=='Vendor':header.append('Pending Amount (INR)')
        sheet.append(header)
        for ri,record in enumerate(records,2):
            row=[record['id']]
            for k in keys:row.append(record[k]/100 if k in ('amount','paid') else str(record[k]))
            if kind=='Vendor':row.append(f'=G{ri}-H{ri}')
            sheet.append(row)
            for col,k in enumerate(keys,2):
                if k in ('amount','paid'):sheet.cell(ri,col).number_format='#,##0.00;[Red](#,##0.00);-'
                if k in DIGIT_FIELDS:sheet.cell(ri,col).number_format='@'
            if kind=='Vendor':sheet.cell(ri,len(header)).number_format='#,##0.00;[Red](#,##0.00);-'
        for cell in sheet[1]:
            cell.fill=PatternFill('solid',fgColor='174A78');cell.font=Font(color='FFFFFF',bold=True)
        sheet.freeze_panes='A2';sheet.sheet_view.showGridLines=False
        for col,title in enumerate(header,1):sheet.column_dimensions[get_column_letter(col)].width=38 if title=='Details' else max(16,min(29,len(title)+4))
        if records:
            table=XTable(displayName=kind+'Table',ref=f'A1:{get_column_letter(len(header))}{len(records)+1}')
            table.tableStyleInfo=TableStyleInfo(name='TableStyleMedium2',showRowStripes=True)
            sheet.add_table(table)
        total=sum(r['amount'] for r in records)/100
        paid=sum(r.get('paid',0) for r in records)/100
        summary.append([kind,len(records),total,paid,total-paid if kind=='Vendor' else 0])
    for cell in summary[1]:cell.font=Font(bold=True,color='FFFFFF');cell.fill=PatternFill('solid',fgColor='174A78')
    for col in 'ABCDE':summary.column_dimensions[col].width=27
    for row in summary.iter_rows(min_row=2,min_col=3,max_col=5):
        for cell in row:cell.number_format='#,##0.00;[Red](#,##0.00);-'
    summary.sheet_view.showGridLines=False
    wb.save(filename)

class Window(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Personal Business Records | Offline');self.geometry('1180x760');self.minsize(870,570)
        self.db=DB();self.report_ui={};self.list_ui={}
        ttk.Label(self,text='Personal Business Records',font=('Segoe UI',19,'bold')).pack(anchor='w',padx=16,pady=12)
        self.tabs=ttk.Notebook(self);self.tabs.pack(fill='both',expand=True,padx=10,pady=8)
        for kind in ('Dealership','Vendor'):self.make_reports(kind)
        for kind in ('Dealership','Vendor'):self.make_entries(kind)
        self.make_backup();self.refresh()
        self.protocol('WM_DELETE_WINDOW',self.close)

    def make_tree(self,parent,columns,stretch=True):
        frame=ttk.Frame(parent);frame.pack(fill='both',expand=stretch)
        tree=ttk.Treeview(frame,columns=columns,show='headings',height=12)
        for col in columns:tree.heading(col,text=col);tree.column(col,width=160,minwidth=90,stretch=True)
        vert=ttk.Scrollbar(frame,command=tree.yview);horiz=ttk.Scrollbar(frame,orient='horizontal',command=tree.xview)
        tree.configure(yscrollcommand=vert.set,xscrollcommand=horiz.set)
        tree.grid(row=0,column=0,sticky='nsew');vert.grid(row=0,column=1,sticky='ns');horiz.grid(row=1,column=0,sticky='ew')
        frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
        return tree

    def make_reports(self,kind):
        panel=ttk.Frame(self.tabs,padding=12);self.tabs.add(panel,text=kind+' Report')
        control=ttk.Frame(panel);control.pack(fill='x',pady=7)
        period=tk.StringVar(value='Monthly');day=tk.StringVar(value=date.today().isoformat())
        ttk.Label(control,text='Period:').pack(side='left')
        for v in ('Daily','Weekly','Monthly','Yearly','All time'):
            ttk.Radiobutton(control,text=v,variable=period,value=v,command=lambda k=kind:self.draw_report(k)).pack(side='left',padx=5)
        ttk.Label(control,text='As of:').pack(side='left',padx=(17,4))
        ttk.Entry(control,textvariable=day,width=12).pack(side='left')
        ttk.Button(control,text='Apply',command=lambda:self.draw_report(kind)).pack(side='left',padx=5)
        ttk.Button(control,text='PDF',command=lambda:self.export_report(kind,'pdf')).pack(side='right')
        ttk.Button(control,text='CSV',command=lambda:self.export_report(kind,'csv')).pack(side='right',padx=6)
        totals=ttk.Treeview(panel,columns=('Metric','Value'),show='headings',height=5)
        for name in ('Metric','Value'):totals.heading(name,text=name);totals.column(name,width=240,stretch=True)
        ttk.Label(panel,text=kind+' Summary',font=('Segoe UI',12,'bold')).pack(anchor='w',pady=(10,3))
        totals.pack(fill='x',pady=4)
        ttk.Label(panel,text=kind+' Daily / Period Details',font=('Segoe UI',12,'bold')).pack(anchor='w',pady=(9,3))
        head=[label for k,label in FIELDS[kind]]
        if kind=='Vendor':head.append('Pending Amount')
        detail=self.make_tree(panel,head)
        self.report_ui[kind]=(period,day,totals,detail)

    def range_rows(self,kind):
        period,day,_,_=self.report_ui[kind];end=check_date(day.get());rule=period.get()
        if rule=='Daily':start=end
        elif rule=='Weekly':start=end-timedelta(days=end.weekday())
        elif rule=='Monthly':start=end.replace(day=1)
        elif rule=='Yearly':start=end.replace(month=1,day=1)
        else:start=date.min
        return [r for r in self.db.rows(kind) if start<=date.fromisoformat(r['date'])<=end]

    def report_values(self,kind):
        records=self.range_rows(kind)
        total=sum(r['amount'] for r in records)
        paid=sum(r.get('paid',0) for r in records)
        metrics=[('Record Count',str(len(records))),('Total Amount',money(total))]
        if kind=='Vendor':metrics.extend([('Paid Amount',money(paid)),('Pending Amount',money(total-paid)),
            ('All-time Pending',money(sum(r['amount']-r['paid'] for r in self.db.rows('Vendor'))))])
        keys=[k for k,_ in FIELDS[kind]]
        data=[]
        for r in records:
            line=[money(r[k]) if k in ('amount','paid') else r[k] for k in keys]
            if kind=='Vendor':line.append(money(r['amount']-r['paid']))
            data.append(line)
        return metrics,data

    def draw_report(self,kind):
        try:metrics,data=self.report_values(kind)
        except ValueError as err:messagebox.showerror('Invalid date',str(err));return
        _,_,totals,detail=self.report_ui[kind]
        for tree,rows in ((totals,metrics),(detail,data)):
            tree.delete(*tree.get_children())
            for row in rows:tree.insert('','end',values=row)

    def make_entries(self,kind):
        panel=ttk.Frame(self.tabs,padding=12);self.tabs.add(panel,text=kind+' Entries')
        bar=ttk.Frame(panel);bar.pack(fill='x',pady=6)
        search=tk.StringVar();ttk.Label(bar,text='Search:').pack(side='left')
        ttk.Entry(bar,textvariable=search,width=40).pack(side='left',padx=8)
        ttk.Button(bar,text='Add',command=lambda:self.edit(kind)).pack(side='left',padx=4)
        ttk.Button(bar,text='Edit Selected',command=lambda:self.edit_selected(kind)).pack(side='left',padx=4)
        ttk.Button(bar,text='Delete Selected',command=lambda:self.delete(kind)).pack(side='left',padx=4)
        keys=[label for k,label in FIELDS[kind]]
        tree=self.make_tree(panel,['ID']+keys+(['Pending Amount'] if kind=='Vendor' else []))
        tree.bind('<Double-1>',lambda _:self.edit_selected(kind))
        search.trace_add('write',lambda *_:self.draw_entries(kind))
        self.list_ui[kind]=(search,tree)

    def draw_entries(self,kind):
        search,tree=self.list_ui[kind];q=search.get().casefold().strip()
        tree.delete(*tree.get_children())
        for r in self.db.rows(kind):
            if q and not any(q in str(val).casefold() for val in r.values()):continue
            vals=[r['id']]+[money(r[k]) if k in ('amount','paid') else r[k] for k,_ in FIELDS[kind]]
            if kind=='Vendor':vals.append(money(r['amount']-r['paid']))
            tree.insert('','end',iid=str(r['id']),values=vals)

    def selected(self,kind):
        sel=self.list_ui[kind][1].selection()
        if not sel:messagebox.showinfo('Select entry','Choose a record first.');return None
        return next((r for r in self.db.rows(kind) if r['id']==int(sel[0])),None)
    def edit(self,kind,old=None):
        form=Entry(self,kind,old);self.wait_window(form)
        if form.result is not None:
            self.db.save(kind,form.result,old['id'] if old else None);self.refresh()
    def edit_selected(self,kind):
        r=self.selected(kind)
        if r:self.edit(kind,r)
    def delete(self,kind):
        r=self.selected(kind)
        if r and messagebox.askyesno('Confirm deletion','Permanently delete this entry?'):
            self.db.delete(kind,r['id']);self.refresh()
    def refresh(self):
        for kind in ('Dealership','Vendor'):
            self.draw_report(kind);self.draw_entries(kind)

    def export_report(self,kind,fmt):
        try:metrics,rows=self.report_values(kind)
        except ValueError as err:messagebox.showerror('Invalid date',str(err));return
        if fmt=='pdf':
            dest=filedialog.asksaveasfilename(defaultextension='.pdf',initialfile=kind.lower()+'_report.pdf',filetypes=[('PDF','*.pdf')])
            if not dest:return
            try:write_pdf(kind+' Report',[label for _,label in FIELDS[kind]]+(['Pending Amount'] if kind=='Vendor' else []),rows,dest,[f'{k}: {v}' for k,v in metrics])
            except Exception as err:messagebox.showerror('PDF error',str(err));return
        else:
            dest=filedialog.asksaveasfilename(defaultextension='.csv',initialfile=kind.lower()+'_report.csv',filetypes=[('CSV','*.csv')])
            if not dest:return
            with open(dest,'w',newline='',encoding='utf-8-sig') as f:
                writer=csv.writer(f);writer.writerow([label for _,label in FIELDS[kind]]+(['Pending Amount'] if kind=='Vendor' else []));writer.writerows(rows)
        messagebox.showinfo('Export complete','Saved to:\n'+dest)

    def make_backup(self):
        panel=ttk.Frame(self.tabs,padding=22);self.tabs.add(panel,text='Backup / Export')
        ttk.Label(panel,text='Choose only the backup format you need:',font=('Segoe UI',13,'bold')).pack(anchor='w',pady=12)
        ttk.Button(panel,text='Export SQL Backup (.sqlite3)',command=self.backup_sql).pack(anchor='w',pady=7)
        ttk.Button(panel,text='Export Excel Backup (.xlsx)',command=self.backup_excel).pack(anchor='w',pady=7)
        ttk.Label(panel,text='SQLite is a complete database copy. Excel contains readable data sheets. Neither export changes your records.').pack(anchor='w',pady=9)
        ttk.Label(panel,text='Stored locally: '+str(DB_PATH),wraplength=900).pack(anchor='w',pady=5)

    def backup_sql(self):
        dest=filedialog.asksaveasfilename(defaultextension='.sqlite3',initialfile='records_backup.sqlite3',filetypes=[('SQLite database','*.sqlite3')])
        if not dest:return
        try:
            if Path(dest).resolve()==DB_PATH.resolve():raise ValueError('Choose a different filename.')
            with sqlite3.connect(dest) as backup:self.db.c.backup(backup)
            messagebox.showinfo('SQL backup saved','Saved to:\n'+dest)
        except (OSError,sqlite3.Error,ValueError) as err:messagebox.showerror('SQL backup error',str(err))
    def backup_excel(self):
        dest=filedialog.asksaveasfilename(defaultextension='.xlsx',initialfile='records_backup.xlsx',filetypes=[('Excel workbooks','*.xlsx')])
        if not dest:return
        try:
            export_excel(dest,self.db.rows('Dealership'),self.db.rows('Vendor'))
            messagebox.showinfo('Excel backup saved','Saved to:\n'+dest)
        except Exception as err:messagebox.showerror('Excel backup error',str(err))
    def close(self):self.db.c.close();self.destroy()

if __name__=='__main__':Window().mainloop()
