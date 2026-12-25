"""Process bottleneck analysis: Microsoft 50BusinessAssignmentsLog (public, GitHub).
Outputs: Process_Bottleneck_Analysis.xlsx with summary, runs, processes, switch bands, data quality."""
import re, pandas as pd, numpy as np
from openpyxl import Workbook
from openpyxl.chart import ScatterChart, Reference, Series
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

SRC = 'Recorded_Business_Tasks.csv'
OUT = 'Process_Bottleneck_Analysis.xlsx'
df = pd.read_csv(SRC, parse_dates=['TimeStamp']).sort_values(['RecordingId','TimeStamp','StepId']).reset_index(drop=True)
norm = lambda s: re.sub(r'[^a-z ]', '', str(s).lower()).strip()
df['EventNorm'] = df['label_EventName'].fillna('').map(norm)
g = df.groupby('RecordingId')
df['GapSec'] = (g['TimeStamp'].shift(-1) - df['TimeStamp']).dt.total_seconds()
df['AppSwitch'] = (df['ApplicationProcessName'].fillna('') != g['ApplicationProcessName'].shift(1).fillna('')) & g.cumcount().gt(0)
TYPING = {'Populate text field in window', 'Send keys', 'MouseAndKeyboard.SendKeys.FocusAndSendKeys'}
df['Typing'] = df['StepName'].isin(TYPING)

rec = g.agg(Process=('ProcessId','first'), Steps=('StepId','size'), Start=('TimeStamp','min'),
            End=('TimeStamp','max'), AppSwitches=('AppSwitch','sum'), TypingSteps=('Typing','sum'),
            Stages=('EventNorm','nunique')).reset_index()
rec['Minutes'] = (rec['End'] - rec['Start']).dt.total_seconds() / 60
rec['SwitchesPer10Steps'] = rec['AppSwitches'] / rec['Steps'] * 10
rec['SwitchBand'] = pd.qcut(rec['SwitchesPer10Steps'], 3, labels=['Low','Mid','High']).astype(str)

bands = rec.groupby('SwitchBand').agg(Runs=('Minutes','size'), MedianMinutes=('Minutes','median'),
            MedianSteps=('Steps','median'), MedianSwitches=('AppSwitches','median')).reindex(['Low','Mid','High']).reset_index()
procs = rec.groupby('Process').agg(Runs=('RecordingId','size'), MedianMinutes=('Minutes','median'),
            MedianSteps=('Steps','median'), MedianSwitches=('AppSwitches','median')).sort_values('MedianMinutes', ascending=False).reset_index()

corr = rec[['Minutes','Steps','AppSwitches']].corr()
proc_r_steps = procs[['MedianMinutes','MedianSteps']].corr().iloc[0,1]
proc_r_switch = procs[['MedianMinutes','MedianSwitches']].corr().iloc[0,1]
r_steps = corr.loc['Minutes','Steps']; r_switch = corr.loc['Minutes','AppSwitches']
step_type_share = df['StepName'].map(lambda s: 'Typing / keys' if s in TYPING else ('Click / press / select' if s in {'Click UI element in window','Press button in window','Select menu option in window','Select tab in window','Select radio button in window','Set checkbox state in window','Set drop-down list value in window'} else 'Other')).value_counts(normalize=True)
apps = df['ApplicationProcessName'].fillna('(none recorded)').value_counts().head(8)
raw_labels = df['label_EventName'].nunique(); norm_labels = df['EventNorm'].nunique()
unlabelled = int(df['label_EventName'].isna().sum())

wb = Workbook()
H = Font(bold=True, color='FFFFFF'); HF = PatternFill('solid', fgColor='1F3864')
def header(ws, row, cols):
    for i, c in enumerate(cols, 1):
        cell = ws.cell(row=row, column=i, value=c); cell.font = H; cell.fill = HF
        cell.alignment = Alignment(wrap_text=True, vertical='center')
def widths(ws, w):
    for i, x in enumerate(w, 1): ws.column_dimensions[get_column_letter(i)].width = x

# Summary
ws = wb.active; ws.title = 'Summary'
ws['A1'] = 'Process bottleneck analysis: 50 recorded business tasks'; ws['A1'].font = Font(bold=True, size=14)
ws['A2'] = 'Source: Microsoft 50BusinessAssignmentsLog (public GitHub dataset). Practice project, not employer data.'
kpis = [
 ('Task runs analysed', len(rec)), ('Business processes', rec['Process'].nunique()),
 ('Recorded steps', len(df)), ('Total recorded time (hours)', round(rec['Minutes'].sum()/60, 2)),
 ('Median run time (minutes)', round(rec['Minutes'].median(), 2)),
 ('Slowest run (minutes)', round(rec['Minutes'].max(), 2)), ('Fastest run (minutes)', round(rec['Minutes'].min(), 2)),
 ('Median steps per run', rec['Steps'].median()), ('Median app switches per run', rec['AppSwitches'].median()),
 ('Correlation: run time vs steps (r)', round(r_steps, 2)), ('Correlation: run time vs app switches (r)', round(r_switch, 2)),
 ('Share of steps that are clicks / presses / selections', round(step_type_share.get('Click / press / select', 0), 3)),
 ('Share of steps that are typing / keystrokes', round(step_type_share.get('Typing / keys', 0), 3)),
 ('Raw event labels', raw_labels), ('Event labels after normalising case and punctuation', norm_labels),
 ('Steps with no event label', unlabelled),
]
header(ws, 4, ['Metric', 'Value'])
for i, (k, v) in enumerate(kpis, 5):
    ws.cell(row=i, column=1, value=k); ws.cell(row=i, column=2, value=v)
r = 5 + len(kpis) + 1
ws.cell(row=r, column=1, value='Key findings').font = Font(bold=True)
findings = [
 f'1. Run time follows step count (r = {r_steps:.2f}). Effort, not app switching, drives duration.',
 f'2. App switching has a weaker link to time (r = {r_switch:.2f}); the High-switch third ran fastest because it had fewer steps.',
 f'3. Clicks and presses are {step_type_share.get("Click / press / select",0):.0%} of steps; typing is {step_type_share.get("Typing / keys",0):.0%}. Repetitive clicking is the main effort.',
 f'4. Process medians range from {procs["MedianMinutes"].min():.1f} to {procs["MedianMinutes"].max():.1f} minutes. Slower processes have more steps (r = {proc_r_steps:.2f}) and more app switches (r = {proc_r_switch:.2f}), so both matter at process level. Each process has only about 3 runs, so treat this as indicative.',
 f'5. Event names are inconsistent: {raw_labels} raw labels reduce to {norm_labels} after normalising. Standard naming is a data-quality fix.',
]
for j, t in enumerate(findings, r + 1): ws.cell(row=j, column=1, value=t)
widths(ws, [70, 16])

# Switch bands
ws2 = wb.create_sheet('Switch bands'); header(ws2, 1, list(bands.columns))
for i, row in enumerate(bands.itertuples(index=False), 2):
    for j, v in enumerate(row, 1): ws2.cell(row=i, column=j, value=round(v, 2) if isinstance(v, float) else v)
widths(ws2, [14, 10, 16, 14, 16])

# Processes
ws3 = wb.create_sheet('Processes'); header(ws3, 1, list(procs.columns))
for i, row in enumerate(procs.itertuples(index=False), 2):
    for j, v in enumerate(row, 1): ws3.cell(row=i, column=j, value=round(v, 2) if isinstance(v, float) else v)
widths(ws3, [14, 8, 16, 14, 18])

# Runs + scatter
ws4 = wb.create_sheet('Runs'); cols = ['RecordingId','Process','Steps','Minutes','AppSwitches','TypingSteps','Stages','SwitchesPer10Steps','SwitchBand']
header(ws4, 1, cols)
for i, row in enumerate(rec[cols].itertuples(index=False), 2):
    for j, v in enumerate(row, 1): ws4.cell(row=i, column=j, value=round(v, 2) if isinstance(v, float) else v)
widths(ws4, [16, 12, 8, 10, 12, 12, 8, 18, 12])
ch = ScatterChart(); ch.title = 'Run time vs steps (165 runs)'; ch.style = 13
ch.x_axis.title = 'Steps'; ch.y_axis.title = 'Minutes'
s = Series(Reference(ws4, min_col=4, min_row=2, max_row=len(rec)+1), Reference(ws4, min_col=3, min_row=2, max_row=len(rec)+1), title='Runs')
s.marker.symbol = 'circle'; s.graphicalProperties.line.noFill = True; ch.series.append(s)
ch.height = 9; ch.width = 16; ws4.add_chart(ch, 'K2')

# Data quality
ws5 = wb.create_sheet('Data quality'); header(ws5, 1, ['Check', 'Result'])
dq = [('Rows', len(df)), ('Runs', len(rec)), ('Missing ApplicationProcessName', int(df['ApplicationProcessName'].isna().sum())),
      ('Missing event label', unlabelled), ('Raw event labels', raw_labels), ('Normalised event labels', norm_labels),
      ('Top applications', ', '.join(f'{k} ({v})' for k, v in apps.items()))]
for i, (k, v) in enumerate(dq, 2): ws5.cell(row=i, column=1, value=k); ws5.cell(row=i, column=2, value=v)
widths(ws5, [36, 90])
wb.save(OUT)
print('saved', OUT); print(bands.round(2).to_string()); print(procs.head(3).round(2).to_string())
print(f'r_steps={r_steps:.3f} r_switch={r_switch:.3f}', step_type_share.round(3).to_dict(), raw_labels, norm_labels)
