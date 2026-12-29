"""Engineering Materials Database – offline desktop edition."""
import json
import math
import sqlite3
import sys
import tkinter as tk
from pathlib import Path
from tkinter import ttk, filedialog, messagebox
from xml.sax.saxutils import escape

from materials import DEFAULTS

TITLE = 'Engineering Materials Database'
FAMILIES = ['Metal', 'Polymer', '3D printing']
PROPS = ['Density', 'Tensile strength', 'Young’s modulus', 'Thermal conductivity', 'Specific heat', 'Stock price']
UNITS = ['g/cm³', 'MPa', 'GPa', 'W/(m·K)', 'J/(kg·K)', '€/kg']
LABELS = [f'{p} ({u})' for p, u in zip(PROPS, UNITS)]
FACTORS = {'cm³': 1, 'mm³': .001, 'L': 1000, 'm³': 1e6, 'in³': 16.387064}
NOTE = ('Screening estimates only. Check supplier data, grade and test conditions. '
        'Printed properties depend on orientation and process. Prices are examples.')
DARK, TEAL, BG, INK = '#122d40', '#00796e', '#edf2f6', '#1b3447'


def number(text):
    text = text.strip().replace(',', '.')
    if not text:
        return None
    try:
        n = float(text)
        if math.isfinite(n) and n >= 0:
            return n
    except ValueError:
        pass
    raise ValueError('Enter a non-negative number.')


def validate(r):
    if not (isinstance(r, list) and len(r) == 9 and isinstance(r[0], str)
            and r[0].strip() and type(r[1]) is int and r[1] in range(3)
            and isinstance(r[-1], str)
            and all(x is None or (type(x) in (float, int) and math.isfinite(x) and x >= 0)
                    for x in r[2:8]) and r[2]):
        raise ValueError('Check the name, family and properties. Density must be positive.')
    if any(len(s) > limit or any(ord(c) < 32 for c in s)
           for s, limit in [(r[0], 90), (r[8], 500)]):
        raise ValueError('Use a single line of up to 90 characters for names and 500 for notes.')
    return r


def fmt(x):
    return '—' if x is None else f'{x:,.7g}'


def matches(r, query, family, bounds):
    if query.casefold() not in (r[0] + ' ' + r[8]).casefold() or family not in (-1, r[1]):
        return False
    for v, (lo, hi) in zip(r[2:8], bounds):
        if lo is not None and (v is None or v < lo):
            return False
        if hi is not None and (v is None or v > hi):
            return False
    return True


def estimate(density, unit, volume, stock, price, qty):
    if not volume or not qty or int(qty) != qty:
        raise ValueError('Use a positive volume and a whole quantity.')
    if stock is None:
        stock = volume
    if stock < volume:
        raise ValueError('Stock volume must cover the part.')
    factor = density * FACTORS[unit] / 1000
    mass = stock * factor * qty
    return volume * factor, mass, None if price is None else mass * price


class Store:
    def __init__(self, path):
        self.conn = sqlite3.connect(path)
        self.conn.execute('CREATE TABLE IF NOT EXISTS materials(id INTEGER PRIMARY KEY AUTOINCREMENT, data TEXT NOT NULL)')

    def rows(self):
        rows = {str(-i): r for i, r in enumerate(DEFAULTS, 1)}
        rows.update((str(i), json.loads(s)) for i, s in self.conn.execute('SELECT id,data FROM materials ORDER BY id'))
        return rows

    def save(self, r, key=None):
        data = json.dumps(validate(r))
        with self.conn:
            if key is not None:
                self.conn.execute('UPDATE materials SET data=? WHERE id=?', (data, key))
                return key
            return str(self.conn.execute('INSERT INTO materials(data) VALUES (?)', (data,)).lastrowid)

    def remove(self, key):
        with self.conn:
            self.conn.execute('DELETE FROM materials WHERE id=?', (key,))

    def restore(self, rows):
        if not isinstance(rows, list):
            raise ValueError('Select a material backup in JSON format.')
        known = {tuple(r) for k, r in self.rows().items() if int(k) > 0}
        new = []
        for r in rows:
            item = tuple(validate(r))
            if item not in known:
                known.add(item)
                new.append((json.dumps(r),))
        with self.conn:
            self.conn.executemany('INSERT INTO materials(data) VALUES (?)', new)
        return len(new)


def excel(path, rows):
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill
    book = Workbook()
    sheet = book.active
    sheet.title = 'Materials'
    sheet.append(['Material', 'Family', *LABELS, 'Notes', 'Origin'])
    for k, r in rows:
        sheet.append([r[0], FAMILIES[r[1]], *r[2:], 'Custom' if int(k) > 0 else 'Reference'])
        for col in (1, 9):
            sheet.cell(sheet.max_row, col).data_type = 's'
    for cell in sheet[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='00796E')
    for col, width in zip('ABCDEFGHIJ', (34,18,20,25,26,38,28,21,65,16)):
        sheet.column_dimensions[col].width = width
    sheet.freeze_panes = 'C2'
    sheet.auto_filter.ref = sheet.dimensions
    book.create_sheet('Notes')['A1'] = NOTE
    book.save(path)


def pdf(path, rows):
    import reportlab
    from reportlab.lib import colors
    from reportlab.lib.styles import ParagraphStyle
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer, PageBreak
    fonts = Path(reportlab.__file__).parent / 'fonts'
    pdfmetrics.registerFont(TTFont('Vera', str(fonts / 'Vera.ttf')))
    doc = SimpleDocTemplate(str(path), title=TITLE, leftMargin=36, rightMargin=36)
    style = ParagraphStyle('text', fontName='Vera', fontSize=9, leading=13, textColor=colors.HexColor(INK))
    content = []
    for offset in range(0, len(rows), 4):
        chunk = rows[offset:offset+4]
        if offset:
            content.append(PageBreak())
        content.extend([Paragraph(TITLE, ParagraphStyle('title', parent=style, fontSize=19, leading=26)), Spacer(1, 20)])
        data = [['Material', 'Family', *LABELS, 'Notes', 'Origin']]
        for k, r in chunk:
            data.append([r[0], FAMILIES[r[1]], *map(fmt, r[2:8]), r[8], 'Custom' if int(k)>0 else 'Reference'])
        cells = [[Paragraph(escape(s), style) for s in line] for line in zip(*data)]
        table = Table(cells, colWidths=[138]+[(doc.width-138)/len(chunk)]*len(chunk), repeatRows=1)
        table.setStyle(TableStyle([('ROWBACKGROUNDS',(0,0),(-1,-1),[colors.HexColor(BG),colors.white]),
                                   ('BACKGROUND',(0,0),(-1,0),colors.HexColor('#bfe9e3')),
                                   ('VALIGN',(0,0),(-1,-1),'TOP'),('TOPPADDING',(0,0),(-1,-1),9),
                                   ('BOTTOMPADDING',(0,0),(-1,-1),9)]))
        content.extend([table, Spacer(1,20), Paragraph(NOTE, style)])
    doc.build(content)


def button(parent, caption, action, primary=False, side='left'):
    b = ttk.Button(parent, text=caption, command=action, style='Accent.TButton' if primary else 'TButton')
    b.pack(side=side, padx=3)
    return b


def line(parent):
    f = ttk.Frame(parent)
    f.pack(fill='x', pady=6)
    return f


def entry(parent, i, title, initial='', choices=None):
    ttk.Label(parent, text=title).grid(row=i,column=0,sticky='w',padx=6,pady=5)
    v = tk.StringVar(value='' if initial is None else str(initial))
    widget = (ttk.Combobox(parent, textvariable=v, values=choices, state='readonly')
              if choices else ttk.Entry(parent, textvariable=v))
    widget.grid(row=i,column=1,sticky='ew',padx=6,pady=5)
    parent.columnconfigure(1,weight=1)
    return v


class App:
    def __init__(self, root, store):
        self.root, self.store = root, store
        self.rows = store.rows()
        self.bounds = [(None,None)]*6
        self.picks = []
        self.order = None
        self.reverse = False
        root.title(TITLE)
        root.geometry(f'{min(1250,root.winfo_screenwidth()-40)}x{min(760,root.winfo_screenheight()-90)}')
        root.minsize(890,560)
        root.configure(bg=BG)
        font = 'Segoe UI' if sys.platform == 'win32' else 'DejaVu Sans'
        style = ttk.Style(root)
        style.theme_use('clam')
        style.configure('.',font=(font,10),foreground=INK,background=BG)
        style.configure('TButton', background='white',bordercolor='#d2dfe6',padding=(9,7),width=0)
        style.configure('Accent.TButton',background=TEAL,foreground='white',bordercolor=TEAL)
        style.map('Accent.TButton',background=[('active','#00635b')])
        style.configure('TEntry',padding=6)
        style.configure('TCombobox',padding=5)
        style.map('TCombobox',fieldbackground=[('readonly','white')])
        style.configure('Treeview',background='white',fieldbackground='white',rowheight=34)
        style.map('Treeview',background=[('selected','#ccece9')],foreground=[('selected',INK)])
        style.configure('Treeview.Heading',font=(font,9,'bold'),padding=7)
        style.configure('Title.TLabel',font=(font,15,'bold'))
        header = tk.Frame(root,bg=DARK,padx=19,pady=14)
        header.pack(fill='x')
        tk.Label(header,text=TITLE,bg=DARK,fg='white',font=(font,16,'bold')).pack(side='left')
        button(header,'+  Add material',self.edit,True,'right')
        button(header,'Mass & cost',self.calculator,False,'right')
        self.compare_btn = button(header,'Compare (0)',self.compare,False,'right')
        body = ttk.Frame(root,padding=(18,6))
        body.pack(fill='both',expand=True)
        bar = line(body)
        self.query = tk.StringVar()
        self.family = tk.StringVar(value='All families')
        self.mine = tk.BooleanVar()
        ttk.Label(bar,text='Search  ').pack(side='left')
        ttk.Entry(bar,textvariable=self.query,width=22).pack(side='left',fill='x',expand=True)
        ttk.Combobox(bar,textvariable=self.family,state='readonly',values=['All families',*FAMILIES],width=14).pack(side='left',padx=8)
        ttk.Checkbutton(bar,text='My materials',variable=self.mine).pack(side='left',padx=6)
        self.filter_btn = button(bar,'Filters',self.filters)
        button(bar,'Reset',self.reset)
        for v in (self.query,self.family,self.mine):
            v.trace_add('write',lambda *_: self.refresh())
        footer = line(body)
        self.status = ttk.Label(footer)
        self.status.pack(side='left')
        button(footer,'Import JSON',self.restore,side='right')
        button(footer,'Backup',self.backup,side='right')
        button(footer,'Excel · visible',lambda:self.export(self.visible,'xlsx'),side='right')
        button(footer,'PDF · visible',lambda:self.export(self.visible,'pdf'),side='right')
        ttk.Label(body,text=NOTE,wraplength=1050).pack(side='bottom',anchor='w',pady=6)
        self.detail = tk.Frame(body,bg='white',width=330)
        self.detail.pack(side='right',fill='y',padx=(14,0))
        self.detail.pack_propagate(False)
        panel = ttk.Frame(body)
        panel.pack(fill='both',expand=True)
        cols = ('pick','name','family','density','tensile','price')
        self.tree = t = ttk.Treeview(panel,columns=cols,show='headings',selectmode='browse')
        for c,title,width,idx in zip(cols,['±','Material','Family','g/cm³','MPa','€/kg'],[44,215,105,73,71,64],[None,0,1,2,3,7]):
            t.heading(c,text=title,command=lambda j=idx:self.sort(j))
            t.column(c,width=width,minwidth=38,stretch=c=='name',anchor='w' if c=='name' else 'center')
        y = ttk.Scrollbar(panel,command=t.yview)
        x = ttk.Scrollbar(panel,orient='horizontal',command=t.xview)
        t.configure(yscrollcommand=y.set,xscrollcommand=x.set)
        y.pack(side='right',fill='y')
        x.pack(side='bottom',fill='x')
        t.pack(fill='both',expand=True)
        t.bind('<<TreeviewSelect>>',lambda _:self.show())
        t.bind('<Button-1>',self.click)
        t.bind('<space>',lambda _:self.toggle(self.selected()))
        t.bind('<Double-1>',lambda e:self.calculator() if t.identify_column(e.x)=='#2' and t.identify_row(e.y) else None)
        self.refresh()

    def dialog(self, title, width=510):
        w = tk.Toplevel(self.root,bg=BG)
        w.title(title)
        w.transient(self.root)
        w.minsize(width,100)
        w.geometry(f'+{max(0,self.root.winfo_rootx()+40)}+{max(0,self.root.winfo_rooty()+20)}')
        w.grab_set()
        w.bind('<Escape>',lambda _:w.destroy())
        content = ttk.Frame(w,padding=16)
        content.pack(fill='both',expand=True)
        ttk.Label(content,text=title,style='Title.TLabel').pack(anchor='w',pady=(0,10))
        return w,content

    def selected(self):
        return next(iter(self.tree.selection()),None)

    def sort(self, idx):
        if idx is None:
            self.picks.clear()
        else:
            self.reverse = idx==self.order and not self.reverse
            self.order = idx
        self.refresh()

    def reset(self):
        self.bounds = [(None,None)]*6
        self.order = None
        self.mine.set(False)
        self.query.set('')
        self.family.set('All families')
        self.refresh()

    def refresh(self, focus=None):
        focus = focus or self.selected()
        self.rows = self.store.rows()
        family = ['All families',*FAMILIES].index(self.family.get())-1
        self.visible = [k for k,r in self.rows.items() if (not self.mine.get() or int(k)>0)
                        and matches(r,self.query.get().strip(),family,self.bounds)]
        if self.order is not None:
            self.visible.sort(key=lambda k:(self.rows[k][self.order] is None,self.rows[k][self.order]),reverse=self.reverse)
        self.tree.delete(*self.tree.get_children())
        for k in self.visible:
            r = self.rows[k]
            self.tree.insert('', 'end',iid=k,values=('✓' if k in self.picks else '□',r[0],FAMILIES[r[1]],fmt(r[2]),fmt(r[3]),fmt(r[7])))
        if self.visible:
            focus = focus if focus in self.visible else self.visible[0]
            self.tree.selection_set(focus)
            self.tree.focus(focus)
            self.tree.see(focus)
        self.status.configure(text=f'{len(self.visible)} materials   •   Tick rows to compare')
        self.filter_btn.configure(text='Filters •' if any(a!=(None,None) for a in self.bounds) else 'Filters')
        self.compare_btn.configure(text=f'Compare ({len(self.picks)})')
        self.show()

    def click(self,event):
        k = self.tree.identify_row(event.y)
        if k and self.tree.identify_column(event.x)=='#1':
            self.toggle(k)
            return 'break'

    def toggle(self,k):
        if not k:
            return
        if k in self.picks:
            self.picks.remove(k)
        elif len(self.picks)<4:
            self.picks.append(k)
        else:
            return messagebox.showinfo(TITLE,'Compare up to four materials.')
        self.refresh(k)

    def show(self):
        for w in self.detail.winfo_children():
            w.destroy()
        k = self.selected()
        if not k:
            tk.Label(self.detail,text='No matches. Reset filters or add a material.',bg='white').pack(pady=25)
            return
        r = self.rows[k]
        head = tk.Frame(self.detail,bg=DARK,padx=16,pady=12)
        head.pack(fill='x')
        tk.Label(head,text=FAMILIES[r[1]].upper()+('   /   CUSTOM' if int(k)>0 else '   /   REFERENCE'),fg='#76dfcd',bg=DARK).pack(anchor='w')
        tk.Label(head,text=r[0],font=('TkDefaultFont',14,'bold'),bg=DARK,fg='white',wraplength=298,justify='left').pack(anchor='w')
        actions = tk.Frame(self.detail,bg='white')
        actions.pack(side='bottom',pady=11)
        button(actions,'PDF',lambda:self.export([k],'pdf'),True)
        button(actions,'Excel',lambda:self.export([k],'xlsx'))
        button(actions,'Edit' if int(k)>0 else 'Duplicate',lambda:self.edit(k))
        if int(k)>0:
            button(actions,'Delete',lambda:self.delete(k))
        for i,v in enumerate(r[2:8]):
            if i!=2 and i!=4:
                tk.Label(self.detail,text={0:'PHYSICAL',1:'MECHANICAL',3:'THERMAL',5:'COST'}[i],fg=TEAL,bg='white',font=('TkDefaultFont',9,'bold')).pack(anchor='w',padx=14,pady=(8,1))
            row = tk.Frame(self.detail,bg='white')
            row.pack(fill='x',padx=14,pady=2)
            tk.Label(row,text=PROPS[i],bg='white',fg=INK).pack(side='left')
            tk.Label(row,text=f'{fmt(v)} {UNITS[i]}',bg='white',fg=INK).pack(side='right')
        notes = tk.Text(self.detail,wrap='word',font='TkDefaultFont',fg='#516878',bd=0,height=4)
        notes.insert('end',r[8])
        notes.configure(state='disabled')
        notes.pack(fill='both',expand=True,padx=16,pady=8)


    def filters(self):
        w,f = self.dialog('Property requirements')
        g = line(f)
        fields = []
        for j,t in enumerate(['Property','Minimum','Maximum']):
            ttk.Label(g,text=t).grid(row=0,column=j,sticky='w',padx=5)
        for i,title in enumerate(LABELS,1):
            ttk.Label(g,text=title).grid(row=i,column=0,sticky='w',padx=5)
            pair = []
            for j,n in enumerate(self.bounds[i-1],1):
                e = ttk.Entry(g,width=11)
                if n is not None:
                    e.insert(0,str(n))
                e.grid(row=i,column=j,padx=5,pady=4)
                pair.append(e)
            fields.append(pair)

        def apply():
            try:
                bounds = [(number(a.get()),number(b.get())) for a,b in fields]
                if any(a is not None and b is not None and a>b for a,b in bounds):
                    raise ValueError('Minimum cannot exceed maximum.')
                self.bounds = bounds
                w.destroy()
                self.refresh()
            except ValueError as ex:
                messagebox.showerror(TITLE,str(ex),parent=w)
        button(line(f),'Apply filters',apply,True)

    def edit(self, k=None):
        update = k is not None and int(k)>0
        r = self.rows[k][:] if k else ['',0,*([None]*6),'']
        if k and not update:
            r[0] += ' copy'
        w,f = self.dialog('Edit material' if update else 'Add material',560)
        g = line(f)
        name = entry(g,0,'Material name',r[0])
        family = entry(g,1,'Family',FAMILIES[r[1]],FAMILIES)
        values = [entry(g,i+2,t,r[i+2]) for i,t in enumerate(LABELS)]
        notes = entry(g,8,'Aliases, source or notes',r[8])
        ttk.Label(f,text='Name and density are required. Leave unknown properties blank.').pack()

        def save():
            try:
                data = [name.get().strip(),FAMILIES.index(family.get()),*[number(v.get()) for v in values],notes.get()]
                key = self.store.save(data,k if update else None)
                w.destroy()
                self.reset()
                self.mine.set(True)
                self.refresh(key)
            except (ValueError, sqlite3.Error) as ex:
                messagebox.showerror(TITLE,str(ex),parent=w)
        button(line(f),'Save material',save,True)

    def delete(self,k):
        if messagebox.askyesno(TITLE,'Delete '+self.rows[k][0]+'?'):
            self.store.remove(k)
            if k in self.picks:
                self.picks.remove(k)
            self.refresh()

    def compare(self):
        if not self.picks:
            return messagebox.showinfo(TITLE,'Tick up to four rows in the first column.')
        keys = self.picks[:]
        w,f = self.dialog('Compare materials',650)
        g = line(f)
        columns = [['Material','Family',*LABELS,'Notes']]
        for k in keys:
            r = self.rows[k]
            columns.append([r[0],FAMILIES[r[1]],*map(fmt,r[2:8]),r[8]])
        width = min(200,(self.root.winfo_screenwidth()-360)//len(keys))
        for j,column in enumerate(columns):
            for i,text in enumerate(column):
                cell = tk.Label(g,text=text,wraplength=width if j else 235,justify='left',anchor='w',
                                padx=8,pady=8,fg='white' if not i else INK,bg=DARK if not i else ('white' if i%2 else '#deedea'))
                cell.grid(row=i,column=j,sticky='nsew')
            g.columnconfigure(j,weight=1)
        bar = line(f)
        for ext in ['pdf','xlsx']:
            button(bar,ext.upper(),lambda x=ext:self.export(keys,x),True)
        button(bar,'Clear selection',lambda:(w.destroy(),self.sort(None)))

    def calculator(self):
        w,f = self.dialog('Mass & cost',535)
        g = line(f)
        keys = list(self.rows)
        names = [f'{i+1}. {self.rows[k][0]}' for i,k in enumerate(keys)]
        mat = entry(g,0,'Material',names[keys.index(self.selected() or keys[0])],names)
        unit = entry(g,1,'Volume unit','cm³',list(FACTORS))
        vol = entry(g,2,'Part volume',100)
        stock = entry(g,3,'Stock volume per part')
        price = entry(g,4,'Price (€/kg)')
        qty = entry(g,5,'Quantity',1)
        ttk.Label(f,text='Use net material volume. Blank stock volume defaults to part volume. Excludes labor, processing and tax.',wraplength=465).pack(pady=8)
        out = tk.Label(f,bg='#d5eee9',fg=INK,padx=15,pady=15,justify='left',anchor='w',font=('TkDefaultFont',12),wraplength=460)
        out.pack(fill='x')

        def recalc(*_):
            try:
                rho = self.rows[keys[names.index(mat.get())]][2]
                mass,total,cost = estimate(rho,unit.get(),*[number(v.get()) for v in [vol,stock,price,qty]])
                money = 'Enter price' if cost is None else f'€ {cost:,.2f}'
                out.configure(text=f'Density     {fmt(rho)} g/cm³\nPart mass     {fmt(mass)} kg\nTotal stock mass     {fmt(total)} kg\nEstimated stock cost     {money}')
            except ValueError as ex:
                out.configure(text=str(ex))

        def change(*_):
            n = self.rows[keys[names.index(mat.get())]][7]
            price.set('' if n is None else n)
        for v in (unit,vol,stock,price,qty):
            v.trace_add('write',recalc)
        mat.trace_add('write',change)
        change()

    def export(self,keys,ext):
        if not keys:
            return messagebox.showinfo(TITLE,'No materials to export.')
        path = filedialog.asksaveasfilename(parent=self.root.grab_current() or self.root,initialfile='Materials.'+ext,
                                            defaultextension='.'+ext,filetypes=[(ext.upper(),'*.'+ext)])
        if path:
            try:
                (pdf if ext=='pdf' else excel)(path,[(k,self.rows[k]) for k in keys])
            except Exception as ex:
                messagebox.showerror('Export failed',str(ex))

    def backup(self):
        path = filedialog.asksaveasfilename(initialfile='materials.json',defaultextension='.json',filetypes=[('JSON','*.json')])
        if path:
            try:
                rows = [r for k,r in self.rows.items() if int(k)>0]
                Path(path).write_text(json.dumps(rows,ensure_ascii=False,indent=2),encoding='utf8')
            except OSError as ex:
                messagebox.showerror(TITLE,str(ex))

    def restore(self):
        path = filedialog.askopenfilename(filetypes=[('JSON','*.json')])
        if path:
            try:
                n = self.store.restore(json.loads(Path(path).read_text(encoding='utf-8-sig')))
                self.reset()
                self.mine.set(True)
                messagebox.showinfo(TITLE,f'Imported {n} new materials.')
            except (OSError,ValueError,sqlite3.Error,OverflowError) as ex:
                messagebox.showerror(TITLE,str(ex))


def smoke(folder):
    folder.mkdir(exist_ok=True,parents=True)
    root = tk.Tk()
    root.withdraw()
    store = Store(folder/'test.sqlite')
    app = App(root,store)
    assert len(app.visible)==26
    app.query.set('6061')
    assert len(app.visible)==1
    app.toggle('-1')
    app.reset()
    app.toggle('-2')
    for action in (app.compare,app.filters,app.edit,app.calculator):
        action()
        root.update()
        for w in root.winfo_children():
            if isinstance(w,tk.Toplevel):
                w.destroy()
    assert store.restore([DEFAULTS[0]])==1
    assert store.restore([DEFAULTS[0]])==0
    app.mine.set(True)
    assert len(app.visible)==1
    k = app.visible[0]
    store.save(['Test',1,1,None,None,None,None,2,'Žična zlitina'],k)
    assert store.rows()[k][0]=='Test'
    store.remove(k)
    assert matches(DEFAULTS[0],'',0,[(2,3)])
    assert not matches(DEFAULTS[0],'',0,[(4,None)])
    assert abs(estimate(2.7,'cm³',100,150,6,2)[2]-4.86)<1e-8
    rows = list(store.rows().items())
    excel(folder/'check.xlsx',rows)
    pdf(folder/'check.pdf',rows)
    store.conn.close()
    root.destroy()
    (folder/'passed.txt').write_text('OK')


if __name__ == '__main__':
    if len(sys.argv)==3 and sys.argv[1]=='--smoke':
        smoke(Path(sys.argv[2]))
    else:
        directory = Path.home()/'.engineering-materials'
        directory.mkdir(exist_ok=True)
        db = Store(directory/'materials.sqlite3')
        window = tk.Tk()
        App(window,db)
        window.mainloop()
        db.conn.close()

