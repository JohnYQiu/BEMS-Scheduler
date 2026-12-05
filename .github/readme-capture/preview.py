import html
from pathlib import Path

from openpyxl import load_workbook

source = Path(__file__).with_name('outputs') / 'schedule.xlsx'
wb = load_workbook(source, read_only=True)
header, *seats = list(wb['Assignments'].values)[1:11]
wb.close()


def cell(value, tag='td', class_name=''):
    return f'<{tag} class="{class_name}">{html.escape(str(value or ""))}</{tag}>'


table_head = '<tr>' + ''.join(cell(value, 'th', 'email' if i == 5 else '') for i, value in enumerate(header)) + '</tr>'
table_body = ''.join(
    f'<tr class="{"open" if values[-1] == "Open" else ""}">'
    + ''.join(cell(value, class_name='email' if i == 5 else '') for i, value in enumerate(values))
    + '</tr>'
    for values in seats
)
print(f'''<!doctype html><meta charset="utf-8">
<style>
* {{box-sizing:border-box}} body {{margin:0;background:#fff;font:15px system-ui;color:#1b2e43}}
main {{margin:24px auto;width:930px;border:1px solid #cbd8e4;border-radius:8px;overflow:hidden}}
header {{padding:16px 18px;background:#eef4fa;border-bottom:1px solid #cbd8e4}}
h1 {{font-size:23px;margin:0 0 5px}} p {{margin:0;color:#455971}}
table {{width:100%;border-collapse:collapse;text-align:left}}
td,th {{padding:9px 11px;border-bottom:1px solid #e0e9f2;white-space:nowrap}}
th {{background:#1f3864;color:#fff;font-weight:650}} th.email {{background:#266159}}
tr.open td {{background:#ffe0e0}} td.email {{font-family:ui-monospace,monospace;font-size:13px}}
</style>
<main><header><h1>Assignments</h1><p>Sample workbook preview · Move members by editing the Member email column.</p></header>
<table><thead>{table_head}</thead><tbody>{table_body}</tbody></table></main>''')
