"""Personal Business Records - offline dealership/vendor manager (Flet: Android + desktop)."""
import csv
import io
import os
import sqlite3
from datetime import date, timedelta
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

import flet as ft

# Android gives every app a private storage folder through FLET_APP_STORAGE_DATA.
_base = os.environ.get('FLET_APP_STORAGE_DATA') or os.environ.get('LOCALAPPDATA') or str(Path.home())
DATA_DIR = Path(_base) / 'PersonalBusinessRecords'
DATA_DIR.mkdir(parents=True, exist_ok=True)
DB_PATH = DATA_DIR / 'records.sqlite3'

FIELDS = {
    'Dealership': [('dealership_name', 'Dealership Name'), ('no', 'No.'), ('date', 'Date (YYYY-MM-DD)'),
                   ('cod_no', 'CoD No.'), ('rvsf_name', 'RVSF Name'), ('amount', 'Amount (INR)'), ('details', 'Details')],
    'Vendor': [('vendor_name', 'Vendor Name'), ('no', 'No.'), ('date', 'Date (YYYY-MM-DD)'),
               ('category', 'Category'), ('vehicle_no', 'Vehicle No.'), ('amount', 'Amount (INR)'),
               ('paid', 'Paid Amount (INR)'), ('details', 'Details')],
}
DIGIT_FIELDS = {'no', 'cod_no', 'vehicle_no'}
PERIODS = ('Daily', 'Weekly', 'Monthly', 'Yearly', 'All time')
VIEWS = ('Dealership Report', 'Vendor Report', 'Dealership Entries', 'Vendor Entries', 'Backup')


def money(v):
    return f'Rs. {Decimal(v) / 100:,.2f}'


def parse_amount(raw, allow_zero=False):
    try:
        n = Decimal(raw.strip())
        if not n.is_finite() or n < 0 or n > 100000000 or (n == 0 and not allow_zero):
            raise ValueError
        p = int((n * 100).quantize(Decimal('1'), rounding=ROUND_HALF_UP))
        if p == 0 and not allow_zero:
            raise ValueError
        return p
    except (ValueError, InvalidOperation):
        raise ValueError('Enter a valid positive amount (Paid may be zero).') from None


def check_date(v):
    try:
        d = date.fromisoformat(v.strip())
        if v.strip() != d.isoformat():
            raise ValueError
        return d
    except ValueError:
        raise ValueError('Enter a date in YYYY-MM-DD format.') from None


class DB:
    def __init__(self):
        self.c = sqlite3.connect(DB_PATH, check_same_thread=False)
        self.c.row_factory = sqlite3.Row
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

    def rows(self, kind):
        return [dict(r) for r in self.c.execute(f'SELECT * FROM {kind.lower()} ORDER BY date DESC, id DESC')]

    def save(self, kind, record, pk=None):
        table = kind.lower()
        if pk is None:
            self.c.execute(
                f'INSERT INTO {table} ({",".join(record)}) VALUES ({",".join("?" for _ in record)})',
                tuple(record.values()))
        else:
            self.c.execute(
                f'UPDATE {table} SET {",".join(k + "=?" for k in record)} WHERE id=?',
                (*record.values(), pk))
        self.c.commit()

    def delete(self, kind, pk):
        self.c.execute(f'DELETE FROM {kind.lower()} WHERE id=?', (pk,))
        self.c.commit()


def headers(kind):
    return [label for _, label in FIELDS[kind]] + (['Pending Amount'] if kind == 'Vendor' else [])


def range_rows(db, kind, period, day_text):
    end = check_date(day_text)
    if period == 'Daily':
        start = end
    elif period == 'Weekly':
        start = end - timedelta(days=end.weekday())
    elif period == 'Monthly':
        start = end.replace(day=1)
    elif period == 'Yearly':
        start = end.replace(month=1, day=1)
    else:
        start = date.min
    return [r for r in db.rows(kind) if start <= date.fromisoformat(r['date']) <= end]


def report_values(db, kind, period, day_text):
    records = range_rows(db, kind, period, day_text)
    total = sum(r['amount'] for r in records)
    paid = sum(r.get('paid', 0) for r in records)
    metrics = [('Record Count', str(len(records))), ('Total Amount', money(total))]
    if kind == 'Vendor':
        metrics.extend([
            ('Paid Amount', money(paid)),
            ('Pending Amount', money(total - paid)),
            ('All-time Pending', money(sum(r['amount'] - r['paid'] for r in db.rows('Vendor')))),
        ])
    keys = [k for k, _ in FIELDS[kind]]
    data = []
    for r in records:
        line = [money(r[k]) if k in ('amount', 'paid') else r[k] for k in keys]
        if kind == 'Vendor':
            line.append(money(r['amount'] - r['paid']))
        data.append(line)
    return metrics, data


def record_text(kind, r):
    lines = [kind + ' entry']
    for k, label in FIELDS[kind]:
        lines.append(f"{label}: {money(r[k]) if k in ('amount', 'paid') else r[k]}")
    if kind == 'Vendor':
        lines.append('Pending Amount: ' + money(r['amount'] - r['paid']))
    return '\n'.join(lines)


def csv_bytes(header, rows):
    buf = io.StringIO(newline='')
    writer = csv.writer(buf)
    writer.writerow(header)
    writer.writerows(rows)
    return buf.getvalue().encode('utf-8-sig')


def export_excel(dealers, vendors):
    try:
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill
        from openpyxl.worksheet.table import Table as XTable, TableStyleInfo
        from openpyxl.utils import get_column_letter
    except ImportError:
        raise RuntimeError('openpyxl is not installed in this app build.') from None
    wb = Workbook()
    summary = wb.active
    summary.title = 'Summary'
    summary.append(['Type', 'Records', 'Total Amount (INR)', 'Paid Amount (INR)', 'Pending Amount (INR)'])
    for kind, records in [('Dealership', dealers), ('Vendor', vendors)]:
        sheet = wb.create_sheet(kind)
        keys = [k for k, _ in FIELDS[kind]]
        header = ['ID'] + [title for _, title in FIELDS[kind]]
        if kind == 'Vendor':
            header.append('Pending Amount (INR)')
        sheet.append(header)
        for ri, record in enumerate(records, 2):
            row = [record['id']]
            for k in keys:
                row.append(record[k] / 100 if k in ('amount', 'paid') else str(record[k]))
            if kind == 'Vendor':
                row.append(f'=G{ri}-H{ri}')
            sheet.append(row)
            for col, k in enumerate(keys, 2):
                if k in ('amount', 'paid'):
                    sheet.cell(ri, col).number_format = '#,##0.00;[Red](#,##0.00);-'
                if k in DIGIT_FIELDS:
                    sheet.cell(ri, col).number_format = '@'
            if kind == 'Vendor':
                sheet.cell(ri, len(header)).number_format = '#,##0.00;[Red](#,##0.00);-'
        for cell in sheet[1]:
            cell.fill = PatternFill('solid', fgColor='174A78')
            cell.font = Font(color='FFFFFF', bold=True)
        sheet.freeze_panes = 'A2'
        sheet.sheet_view.showGridLines = False
        for col, title in enumerate(header, 1):
            sheet.column_dimensions[get_column_letter(col)].width = 38 if title == 'Details' else max(16, min(29, len(title) + 4))
        if records:
            table = XTable(displayName=kind + 'Table', ref=f'A1:{get_column_letter(len(header))}{len(records) + 1}')
            table.tableStyleInfo = TableStyleInfo(name='TableStyleMedium2', showRowStripes=True)
            sheet.add_table(table)
        total = sum(r['amount'] for r in records) / 100
        paid = sum(r.get('paid', 0) for r in records) / 100
        summary.append([kind, len(records), total, paid, total - paid if kind == 'Vendor' else 0])
    for cell in summary[1]:
        cell.font = Font(bold=True, color='FFFFFF')
        cell.fill = PatternFill('solid', fgColor='174A78')
    for col in 'ABCDE':
        summary.column_dimensions[col].width = 27
    for row in summary.iter_rows(min_row=2, min_col=3, max_col=5):
        for cell in row:
            cell.number_format = '#,##0.00;[Red](#,##0.00);-'
    summary.sheet_view.showGridLines = False
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def main(page: ft.Page):
    page.title = 'Personal Business Records'
    page.padding = 0
    db = DB()
    S = {
        'view': VIEWS[0], 'form': None, 'confirm': None,
        'period': {'Dealership': 'Monthly', 'Vendor': 'Monthly'},
        'day': {'Dealership': date.today().isoformat(), 'Vendor': date.today().isoformat()},
        'search': {'Dealership': '', 'Vendor': ''},
    }
    share = ft.Share()

    async def share_text(text):
        try:
            await share.share_text(text, title='Share')
        except Exception:
            pass

    nav = ft.Row(scroll=ft.ScrollMode.AUTO, spacing=6)
    body = ft.Column(expand=True, scroll=ft.ScrollMode.AUTO, spacing=8)

    def card(*controls):
        return ft.Card(content=ft.Container(padding=12, content=ft.Column(list(controls), spacing=4)))

    def go(view):
        S['view'], S['form'], S['confirm'] = view, None, None
        render()

    async def save(status, name, data):
        try:
            path = await ft.FilePicker().save_file(file_name=name, src_bytes=data)
            status.value = f'Saved: {path}' if path else 'Export finished (nothing is saved if you cancelled).'
        except Exception as ex:
            status.value = f'Export error: {ex}'
        page.update()

    # ---------- Reports ----------
    def build_report(kind):
        status = ft.Text('')
        day = ft.TextField(label='As of date (YYYY-MM-DD)', value=S['day'][kind])

        def pick(p):
            S['period'][kind] = p
            S['day'][kind] = day.value
            render()

        def apply(e):
            S['day'][kind] = day.value
            render()

        async def export_csv(e):
            try:
                _, data = report_values(db, kind, S['period'][kind], day.value)
            except ValueError as ex:
                status.value = str(ex)
                page.update()
                return
            await save(status, kind.lower() + '_report.csv', csv_bytes(headers(kind), data))

        async def share_report(e):
            try:
                metrics, data = report_values(db, kind, S['period'][kind], day.value)
            except ValueError as ex:
                status.value = str(ex)
                page.update()
                return
            text = f"{kind} report ({S['period'][kind]}, as of {day.value})\n" + '\n'.join(f'{k}: {v}' for k, v in metrics)
            await share_text(text)

        chips = ft.Row(wrap=True, spacing=6, controls=[
            (ft.Button if p == S['period'][kind] else ft.OutlinedButton)(
                content=p, on_click=lambda e, p=p: pick(p)) for p in PERIODS])
        body.controls += [
            chips, day,
            ft.Row(wrap=True, controls=[ft.Button(content='Apply', on_click=apply),
                    ft.OutlinedButton(content='Export CSV', on_click=export_csv),
                    ft.OutlinedButton(content='Share summary', on_click=share_report)]),
            status,
        ]
        try:
            metrics, data = report_values(db, kind, S['period'][kind], S['day'][kind])
        except ValueError as ex:
            body.controls.append(ft.Text(str(ex), color=ft.Colors.RED))
            return
        body.controls.append(ft.Text(kind + ' Summary', size=16, weight=ft.FontWeight.BOLD))
        body.controls.append(card(*[ft.Text(f'{k}: {v}') for k, v in metrics]))
        body.controls.append(ft.Text(kind + ' Details', size=16, weight=ft.FontWeight.BOLD))
        if not data:
            body.controls.append(ft.Text('No records in this period.'))
        for row in data:
            body.controls.append(card(*[
                ft.Text(f'{label}: {val}', weight=ft.FontWeight.BOLD if i == 0 else None)
                for i, (label, val) in enumerate(zip(headers(kind), row))]))

    # ---------- Entries ----------
    def build_entries(kind):
        lst = ft.Column(spacing=8)

        def ask(value):
            S['confirm'] = value
            fill()
            page.update()

        def do_delete(pk):
            db.delete(kind, pk)
            S['confirm'] = None
            fill()
            page.update()

        def entry_card(r):
            lines = [ft.Text(f"{label}: {money(r[k]) if k in ('amount', 'paid') else r[k]}")
                     for k, label in FIELDS[kind]]
            if kind == 'Vendor':
                lines.append(ft.Text('Pending Amount: ' + money(r['amount'] - r['paid'])))
            if S['confirm'] == (kind, r['id']):
                actions = ft.Row(wrap=True, controls=[
                    ft.Text('Delete permanently?'),
                    ft.Button(content='Yes, delete', on_click=lambda e: do_delete(r['id'])),
                    ft.OutlinedButton(content='No', on_click=lambda e: ask(None))])
            else:
                async def do_share(e, r=r):
                    await share_text(record_text(kind, r))

                actions = ft.Row(wrap=True, controls=[
                    ft.OutlinedButton(content='Share', on_click=do_share),
                    ft.OutlinedButton(content='Edit', on_click=lambda e: open_form(kind, r)),
                    ft.OutlinedButton(content='Delete', on_click=lambda e: ask((kind, r['id'])))])
            return card(*lines, actions)

        def fill():
            lst.controls.clear()
            q = S['search'][kind].casefold().strip()
            for r in db.rows(kind):
                if q and not any(q in str(v).casefold() for v in r.values()):
                    continue
                lst.controls.append(entry_card(r))
            if not lst.controls:
                lst.controls.append(ft.Text('No records.'))

        def on_search(e):
            S['search'][kind] = e.control.value or ''
            fill()
            page.update()

        body.controls += [
            ft.Button(content='+ Add ' + kind + ' entry', on_click=lambda e: open_form(kind)),
            ft.TextField(label='Search', value=S['search'][kind], on_change=on_search),
            lst,
        ]
        fill()

    # ---------- Add / edit form ----------
    def open_form(kind, old=None):
        S['form'] = {'kind': kind, 'old': old}
        render()

    def build_form():
        kind, old = S['form']['kind'], S['form']['old']
        fields = {}
        err = ft.Text('', color=ft.Colors.RED)
        pending = ft.Text('')

        def update_pending(e=None):
            try:
                amt = parse_amount(fields['amount'].value or '')
                paid = parse_amount(fields['paid'].value or '', True)
                pending.value = ('Pending Amount: ' + money(amt - paid)) if paid <= amt else 'Paid cannot exceed amount'
            except ValueError:
                pending.value = 'Pending Amount: complete amount fields'
            if e is not None:
                page.update()

        for key, label in FIELDS[kind]:
            if old:
                init = f'{old[key] / 100:.2f}' if key in ('amount', 'paid') else str(old[key])
            else:
                init = date.today().isoformat() if key == 'date' else '0' if key == 'paid' else ''
            kw = {}
            if key == 'details':
                kw = dict(multiline=True, min_lines=3, max_lines=6)
            elif key in DIGIT_FIELDS or key in ('amount', 'paid'):
                kw = dict(keyboard_type=ft.KeyboardType.NUMBER)
            if kind == 'Vendor' and key in ('amount', 'paid'):
                kw['on_change'] = update_pending
            fields[key] = ft.TextField(label=label, value=init, **kw)

        def submit(e):
            try:
                record = {}
                for key, title in FIELDS[kind]:
                    text = (fields[key].value or '').strip()
                    if key != 'details' and not text:
                        raise ValueError(title + ' is required.')
                    if key in DIGIT_FIELDS and not (text.isascii() and text.isdecimal()):
                        raise ValueError(title + ' accepts only digits.')
                    if key == 'date':
                        text = check_date(text).isoformat()
                    if key in ('amount', 'paid'):
                        text = parse_amount(text, key == 'paid')
                    record[key] = text
                if kind == 'Vendor' and record['paid'] > record['amount']:
                    raise ValueError('Paid Amount cannot exceed Amount.')
            except ValueError as ex:
                err.value = str(ex)
                page.update()
                return
            db.save(kind, record, old['id'] if old else None)
            S['form'] = None
            render()

        def cancel(e):
            S['form'] = None
            render()

        if kind == 'Vendor':
            update_pending()
        body.controls.append(ft.Text(('Edit ' if old else 'New ') + kind + ' Entry', size=18, weight=ft.FontWeight.BOLD))
        body.controls.extend(fields.values())
        if kind == 'Vendor':
            body.controls.append(pending)
        body.controls += [err, ft.Row([ft.Button(content='Save', on_click=submit),
                                       ft.OutlinedButton(content='Cancel', on_click=cancel)])]

    # ---------- Backup ----------
    def build_backup():
        status = ft.Text('')

        async def sql_backup(e):
            await save(status, 'records_backup.sqlite3', db.c.serialize())

        async def excel_backup(e):
            try:
                data = export_excel(db.rows('Dealership'), db.rows('Vendor'))
            except Exception as ex:
                status.value = 'Excel error: ' + str(ex)
                page.update()
                return
            await save(status, 'records_backup.xlsx', data)

        body.controls += [
            ft.Text('Choose the backup format you need:', size=16, weight=ft.FontWeight.BOLD),
            ft.Button(content='Export SQL Backup (.sqlite3)', on_click=sql_backup),
            ft.Button(content='Export Excel Backup (.xlsx)', on_click=excel_backup),
            status,
            ft.Text('SQLite is a complete database copy. Excel has readable data sheets. '
                    'Neither export changes your records.'),
            ft.Text('Stored on this device: ' + str(DB_PATH), selectable=True),
        ]

    # ---------- Screen switching ----------
    def render():
        nav.controls.clear()
        body.controls.clear()
        if S['form']:
            build_form()
        else:
            for v in VIEWS:
                nav.controls.append((ft.Button if v == S['view'] else ft.OutlinedButton)(
                    content=v, on_click=lambda e, v=v: go(v)))
            kind = S['view'].split()[0]
            if S['view'].endswith('Report'):
                build_report(kind)
            elif S['view'].endswith('Entries'):
                build_entries(kind)
            else:
                build_backup()
        page.update()

    page.add(ft.SafeArea(expand=True, content=ft.Container(
        expand=True, padding=10,
        content=ft.Column(expand=True, spacing=8, controls=[
            ft.Text('Personal Business Records', size=20, weight=ft.FontWeight.BOLD), nav, body]))))
    render()


ft.run(main)
