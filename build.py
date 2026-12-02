"""Generate the small, fictional Canvas grade-review exercise. Requires XlsxWriter."""
from pathlib import Path
import xlsxwriter

book = xlsxwriter.Workbook(Path(__file__).with_name('gradebook-review.xlsx'))
book.set_properties({'title':'Canvas grade return rehearsal','author':'bulldo.gs'})
desk = book.add_worksheet('Grade review')
notes = book.add_worksheet('Facilitator')
def style(**kw):
    return book.add_format({'font_name':'Arial','font_size':11,'valign':'vcenter',**kw})
heading = style(bold=True,font_size=16,font_color='white',bg_color='#203C42')
header = style(bold=True,font_color='white',bg_color='#28555B',text_wrap=True)
edit = style(font_color='#115C81',bg_color='#E2F2F7')
percent = style(num_format='0.0%')
muted = style(italic=True,font_color='#435956')
body = style()
desk.merge_range('A1:G1','Canvas grade return rehearsal',heading)
desk.merge_range('A2:G2','Edit the blue score cells. Enter points, clear the cell or enter EX for an approved excuse.',muted)
labels = ['Practice record','Brief','Lab','Portfolio','Current Score','Final Score','Assignment review']
desk.write_row('A3',labels,header)
maxima = [10,40,50]
desk.write('A4','Points possible',header); desk.write_row('B4',maxima,header)
cases = [
    ('Cedar', [8,None,40], .8,.48,'Review blank'),
    ('Maple', [8,0,40], .48,.48,'Scores recorded'),
    ('Alder', [8,'EX',40], .8,.8,'Scores recorded'),
    ('Birch', [0,None,None], 0,0,'Review blank'),
    ('Aspen', [None,None,None], '',0,'Review blank'),
    ('Elm', ['EX','EX','EX'], '', '', 'All excused'),
]
for row,(name,values,current,final,status) in enumerate(cases,5):
    desk.write(f'A{row}',name,body)
    cells = [f'{col}{row}' for col in 'BCD']
    for cell,value in zip(cells,values):
        desk.write(cell,value,edit)
    valid = ','.join(f'OR(ISBLANK({cell}),EXACT({cell},"EX"),IF(ISNUMBER({cell}),AND({cell}>=0,{cell}<={col}$4),FALSE))' for cell,col in zip(cells,'BCD'))
    span = f'B{row}:D{row}'
    desk.write_formula(f'G{row}',f'=IF(NOT(AND({valid})),"Check input",IF(COUNTBLANK({span})>0,"Review blank",IF(COUNTIF({span},"EX")=3,"All excused","Scores recorded")))',body,status)
    current_possible = '+'.join(f'IF(ISNUMBER({cell}),{col}$4,0)' for cell,col in zip(cells,'BCD'))
    final_possible = '+'.join(f'IF(EXACT({cell},"EX"),0,{col}$4)' for cell,col in zip(cells,'BCD'))
    for col,denom,preview in [('E',current_possible,current),('F',final_possible,final)]:
        desk.write_formula(f'{col}{row}',f'=IF(OR(G{row}="Check input",({denom})=0),"",SUM({span})/({denom}))',percent,preview)
desk.freeze_panes(4,1); desk.set_column('A:A',20); desk.set_column('B:D',13); desk.set_column('E:F',17); desk.set_column('G:G',22)
desk.set_row(0,33); desk.set_row(1,28); desk.set_row(2,29); desk.set_default_row(20); desk.hide_gridlines(2)
notes.write('A1','Lead a four-minute grade review',heading);notes.set_column('A:A',105);notes.hide_gridlines(2)
lines = [
    'These six fictional records use one unweighted, points-based course with three posted assignments.',
    'There are no drop rules, overrides, extra credit, hidden scores or grading periods in this example.',
    'Start on Grade review. Cedar earned 8/10 and 40/50. The 40-point lab has no posted score.',
    'Cedar: Current Score uses 48/60 (80%). Final Score uses 48/100 (48%). Ask what happened to the lab.',
    'Try C5. Type 0 for a recorded zero: both totals are 48%. Clear C5 and the totals diverge again.',
    'Enter EX only for an approved excuse: both totals become 80%. It removes the lab from both denominators.',
    'Birch earned zero on the brief. Both numbers already show 0%, but two grades still need review.',
    'Try an invalid score of 41 for Cedar’s lab. Check input replaces the totals. Clear C5 when done.',
    'Aspen and Elm illustrate missing denominators. An empty calculated score means there is no eligible denominator.',
    'Use this example with fictional records. Keep any actual gradebook review inside your institution’s approved systems.',
    'Read the course policy and source record before deciding about a blank. The worksheet models three posted assignments.',
    'This practice file has no Canvas import columns or grade-publishing action.',
]
for i,line in enumerate(lines,1):
    notes.write(i,0,line,style(text_wrap=True));notes.set_row(i,32)
notes.write_url('A15','https://community.instructure.com/en/instructure/kb/articles/660831-unknown',string='Canvas instructor guide • compare Current Score and Final Score')
notes.write_url('A16','https://td.usnh.edu/TDClient/60/Portal/KB/PrintArticle?ID=1344',string='University of New Hampshire • a local grade passback example')
book.close()
