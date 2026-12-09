"""Build the Excel report (report/FP_Airport_Simulation_Analysis.xlsx).

Tabs: Model A | Proposal Rationale | Model B | Model C | Conclusion
- Model tabs: setup, single-run KPIs (formulas on the raw log data placed to the right),
  charts, then the 10-replication results below with mean / SD / 95% CI formulas.
- Conclusion: single-run comparison, 95% CI comparison and paired t-tests, all as formulas.

Run from the repo root:  python analysis/build_excel_report.py
Then open the file once in Excel (or run the recalculation step) so formula values are cached.
"""
import os
import re

import pandas as pd
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference, ScatterChart, Series
from openpyxl.chart.data_source import NumDataSource, NumRef
from openpyxl.chart.error_bar import ErrorBars
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
import sys
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(ROOT, 'report', 'FP_Airport_Simulation_Analysis.xlsx')

MODELS = {
    'A': dict(folder='A_existing', cfg='Existing_System', label='A - Existing', sheet='Model A',
              title='Model A - Existing System',
              desc='Baseline from the problem statement: 1 + 1 check-in desks, 2 + 2 security lanes, 2 gates, '
                   'every class served only by its own dedicated FIFO queue.',
              units=[1, 1, 2, 2, 2],
              rules=['Dedicated FIFO', 'Dedicated FIFO', 'Dedicated FIFO', 'Dedicated FIFO', 'Shared FIFO']),
    'B': dict(folder='B_proposed_1', cfg='Proposed_System_1', label='B - Proposed 1', sheet='Model B',
              title='Model B - Proposed System 1 (capacity sizing)',
              desc='Every station resized so that design utilisation stays at or below 85% '
                   '(see Proposal Rationale). Queues stay dedicated per class, FIFO.',
              units=[12, 3, 6, 3, 3],
              rules=['Dedicated FIFO', 'Dedicated FIFO', 'Dedicated FIFO', 'Dedicated FIFO', 'Shared FIFO']),
    'C': dict(folder='C_proposed_2', cfg='Proposed_System_2', label='C - Proposed 2', sheet='Model C',
              title='Model C - Proposed System 2 (pooled desks and lanes, Priority first)',
              desc='Same 27 servers as Proposed 1, but pooled: all 15 check-in desks and all 9 security lanes serve '
                   'both classes, and a free desk or lane always takes the next Priority passenger first.',
              units=[12, 3, 6, 3, 3],
              stations=['Check-in desks 1-12', 'Check-in desks 13-15', 'Security lanes 1-6', 'Security lanes 7-9',
                        'Boarding gates'],
              service=['By class: Eco Tri(1.5, 2.5, 4.5), Prio Tri(1.0, 1.5, 2.5)',
                       'By class: Eco Tri(1.5, 2.5, 4.5), Prio Tri(1.0, 1.5, 2.5)',
                       'Triangular(0.8, 1.2, 2.0)', 'Triangular(0.8, 1.2, 2.0)', 'Exponential(mean 0.4)'],
              rules=['Pooled (15 desks), Priority first', 'Pooled (15 desks), Priority first',
                     'Pooled (9 lanes), Priority first', 'Pooled (9 lanes), Priority first',
                     'Shared FIFO']),
}
STATIONS = ['Economy check-in desks', 'Priority check-in desks', 'Regular security lanes',
            'Priority security lanes', 'Boarding gates']
# server names: A/B use EcoDesk/PrioDesk/RegLane/PrioLane; C uses Desk1-15 / Lane1-9 (Desk1-12 and Lane1-6 sit
# where B's Economy/Regular units are, Desk13-15 and Lane7-9 where B's Priority units are)
STATION_PATTERN = [r'EcoDesk\d+|Desk([1-9]|1[0-2])', r'PrioDesk\d+|Desk1[3-5]', r'RegLane\d+|Lane[1-6]',
                   r'PrioLane\d+|Lane[7-9]', r'BoardingGate\d+']
SERVICE = ['Triangular(1.5, 2.5, 4.5)', 'Triangular(1.0, 1.5, 2.5)', 'Triangular(0.8, 1.2, 2.0)',
           'Triangular(0.8, 1.2, 2.0)', 'Exponential(mean 0.4)']
QUEUES = ['EcoCheckInQueue', 'PrioCheckInQueue', 'EcoSecurityQueue', 'PrioSecurityQueue', 'GateQueue']
PAX_HEAD = ['Depart time (min)', 'Passenger', 'Class (1=Eco, 2=Prio)', 'Arrive time (min)', 'Cycle time (min)',
            'Walk to check-in (min)', 'Check-in wait+service (min)', 'Walk to security (min)',
            'Security wait+service (min)', 'Walk to gate (min)', 'Gate wait+service (min)']
STAGES = PAX_HEAD[5:]
QUEUE_HEAD = ['Time (min)', 'Eco check-in queue', 'Prio check-in queue', 'Eco security queue',
              'Prio security queue', 'Gate queue', 'Cumulative arrived', 'Cumulative departed']
ARR_HEAD = ['Arrive time (min)', 'Passenger', 'Class (1=Eco, 2=Prio)']

# ---------- styles ----------
FONT = 'Arial'
NAVY, BLUE_IN, GREEN, GREY = '1F3864', '0000FF', '008000', '7F7F7F'
F_BASE = Font(name=FONT, size=10)
F_TITLE = Font(name=FONT, size=16, bold=True, color=NAVY)
F_SEC = Font(name=FONT, size=12, bold=True, color=NAVY)
F_HEAD = Font(name=FONT, size=10, bold=True, color='FFFFFF')
F_BOLD = Font(name=FONT, size=10, bold=True)
F_INPUT = Font(name=FONT, size=10, color=BLUE_IN)
F_LINK = Font(name=FONT, size=10, color=GREEN)
F_NOTE = Font(name=FONT, size=9, italic=True, color=GREY)
FILL_HEAD = PatternFill('solid', fgColor=NAVY)
FILL_SUB = PatternFill('solid', fgColor='D9E1F2')
FILL_KEY = PatternFill('solid', fgColor='FFF2CC')
THIN = Side(style='thin', color='BFBFBF')
BOX = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical='top')
NUM2, NUM3, PCT, INT = '0.00', '0.000', '0.0%', '#,##0'


def put(ws, ref, value, font=F_BASE, fmt=None, fill=None, border=True, align=None):
    c = ws[ref]
    c.value = value
    c.font = font
    if fmt:
        c.number_format = fmt
    if fill:
        c.fill = fill
    if border:
        c.border = BOX
    if align:
        c.alignment = align
    return c


def header(ws, row, col, names):
    for j, n in enumerate(names):
        put(ws, f'{L(col + j)}{row}', n, F_HEAD, fill=FILL_HEAD,
            align=Alignment(wrap_text=True, vertical='center', horizontal='center'))


def section(ws, ref, text):
    ws[ref].value = text
    ws[ref].font = F_SEC


def note(ws, ref, text):
    ws[ref].value = text
    ws[ref].font = F_NOTE


def paint(chart, colors, line=False):
    for s, c in zip(chart.series, colors):
        if line:
            s.graphicalProperties.line.solidFill = c
            s.graphicalProperties.line.width = 19050
        else:
            s.graphicalProperties.solidFill = c
            s.graphicalProperties.line.solidFill = c


ECO, PRIO = '2A78D6', 'EB6834'
QCOL = ['2A78D6', 'EB6834', '1BAF7A', '8E44AD', '7F7F7F']


def tidy(chart, title, x_title=None, y_title=None, w=15.5, h=7.6, legend=True, y_fmt='0'):
    chart.title = title
    chart.width, chart.height = w, h
    chart.roundedCorners = False
    if chart.title is not None and hasattr(chart.title, 'overlay'):
        chart.title.overlay = False
    if hasattr(chart, 'x_axis'):
        chart.x_axis.delete = False
        chart.y_axis.delete = False
        if x_title:
            chart.x_axis.title = x_title
        if y_title:
            chart.y_axis.title = y_title
        for ax in (chart.x_axis, chart.y_axis):
            if ax.title is not None:
                ax.title.overlay = False
        chart.y_axis.number_format = y_fmt
        chart.y_axis.majorGridlines = chart.y_axis.majorGridlines
        if isinstance(chart, ScatterChart):
            chart.x_axis.number_format = '0'
    if legend and chart.legend is not None:
        chart.legend.position = 'b'
        chart.legend.overlay = False
    elif not legend:
        chart.legend = None
    return chart


# ---------- data readers ----------
def read_log(path):
    header, rows = None, []
    with open(path, encoding='utf-8', errors='replace') as f:
        for line in f.read().splitlines():
            if line.startswith('this.SimTime'):
                header = line.split('\t')
            elif header is not None and line.strip():
                rows.append(line.split('\t'))
    df = pd.DataFrame(rows, columns=header)
    for c in df.columns:
        if c != 'this.obj':
            df[c] = pd.to_numeric(df[c], errors='coerce')
    return header, df


def read_rep(path):
    rows, section_name = [], None
    with open(path, encoding='utf-8', errors='replace') as f:
        for line in f.read().splitlines():
            if line.startswith('***'):
                section_name = line.strip('* ').strip()
                continue
            p = line.split('\t')
            if len(p) == 4 and section_name:
                rows.append([section_name, p[0], p[1], pd.to_numeric(p[2], errors='coerce')])
    return pd.DataFrame(rows, columns=['class', 'object', 'output', 'value'])


REP_MARK = re.compile(r'#####\s*SCENARIO\s+\d+\s*-\s*REPLICATION\s+(\d+)\s*#####')


def read_log_reps(path):
    """{rep: DataFrame} for a JaamSim log holding several replications."""
    out, rep, header, rows = {}, 1, None, []

    def flush():
        if header is not None:
            df = pd.DataFrame(rows, columns=header)
            for c in df.columns:
                if c != 'this.obj':
                    df[c] = pd.to_numeric(df[c], errors='coerce')
            out[rep] = df
    with open(path, encoding='utf-8', errors='replace') as f:
        for line in f.read().splitlines():
            mk = REP_MARK.search(line)
            if mk:
                flush()
                rep, header, rows = int(mk.group(1)), None, []
            elif line.startswith('this.SimTime'):
                header = line.split('\t')
            elif header is not None and line.strip():
                rows.append(line.split('\t'))
    flush()
    return out


def read_rep_reps(path):
    rows, rep, section_name = [], 1, None
    with open(path, encoding='utf-8', errors='replace') as f:
        for line in f.read().splitlines():
            mk = REP_MARK.search(line)
            if mk:
                rep, section_name = int(mk.group(1)), None
                continue
            if line.startswith('***'):
                section_name = line.strip('* ').strip()
                continue
            p = line.split('\t')
            if len(p) == 4 and section_name:
                rows.append([rep, section_name, p[0], p[1], pd.to_numeric(p[2], errors='coerce')])
    return pd.DataFrame(rows, columns=['rep', 'class', 'object', 'output', 'value'])


wb = Workbook()
wb.remove(wb.active)
CELLS = {}  # (model key, name) -> cell ref, for cross-sheet links
RAT, CONC = {}, {}


def build_model_sheet(key):
    m = MODELS[key]
    ws = wb.create_sheet(m['sheet'])
    base = os.path.join(ROOT, 'models', m['folder'], m['cfg'])
    rbase = os.path.join(ROOT, 'replications', m['folder'], m['cfg'] + '_10rep')
    pax_h, pax = read_log(base + '-PassengerLogger.log')
    q_h, q = read_log(base + '-QueueLogger.log')
    a_h, arr = read_log(base + '-ArrivalLogger.log')
    rep = read_rep(base + '.rep')
    rep_pax = read_log_reps(rbase + '-PassengerLogger.log')
    rep_q = read_log_reps(rbase + '-QueueLogger.log')
    rep_arr = read_log_reps(rbase + '-ArrivalLogger.log')
    rep_rep = read_rep_reps(rbase + '.rep')
    ref = {}

    # ----- raw data (right side): one table per run, stacked top to bottom -----
    pc = 13                        # column M: PassengerLogger
    qc = pc + 11 + 1               # QueueLogger
    ac = qc + 8 + 1                # ArrivalLogger
    hc = ac + 3 + 1                # hidden chart helper
    for col, n in ((pc, 11), (qc, 8), (ac, 3)):
        for j in range(n):
            ws.column_dimensions[L(col + j)].width = 13 if j != 1 else 19
        ws.column_dimensions[L(col + n)].width = 3

    def raw_block(top, title, pax_df, q_df, arr_df, orig):
        """Write one run (3 logs side by side). Returns (data_row, rangers, next_top)."""
        ws.cell(top, pc, title).font = Font(name=FONT, size=13, bold=True, color='FFFFFF')
        for c in range(pc, ac + 3):
            ws.cell(top, c).fill = FILL_HEAD
        d0 = top + 4
        for col, name, heads, oh, df in ((pc, 'PassengerLogger.log (one row per passenger who reached the gate)',
                                          PAX_HEAD, orig[0], pax_df),
                                         (qc, 'QueueLogger.log (sampled every 1 min)', QUEUE_HEAD, orig[1], q_df),
                                         (ac, 'ArrivalLogger.log (one row per arrival)', ARR_HEAD, orig[2], arr_df)):
            section(ws, f'{L(col)}{top + 1}', name)
            for j, h in enumerate(oh):
                ws.cell(top + 2, col + j, h).font = F_NOTE
            header(ws, top + 3, col, heads)
            for i, row in enumerate(df.itertuples(index=False)):
                for j, v in enumerate(row):
                    c = ws.cell(d0 + i, col + j, v)
                    c.font = F_BASE
                    if j != 1 and isinstance(v, float):
                        c.number_format = '0' if (col == pc and j == 2) or (col == ac and j == 2) or col == qc and j else NUM3
        n = (len(pax_df), len(q_df), len(arr_df))
        rngs = dict(
            P=lambda j, n=n[0]: f'${L(pc + j)}${d0}:${L(pc + j)}${d0 + n - 1}',
            Q=lambda j, n=n[1]: f'${L(qc + j)}${d0}:${L(qc + j)}${d0 + n - 1}',
            A=lambda j, n=n[2]: f'${L(ac + j)}${d0}:${L(ac + j)}${d0 + n - 1}',
            n=n)
        return d0, rngs, d0 + max(n) + 3

    orig = (pax_h, q_h, a_h)
    RAW_ROW = 4
    D0, R0, nxt = raw_block(RAW_ROW, f"Single run (seed 1): models/{m['folder']}/", pax, q, arr, orig)
    P, Q, A_ = R0['P'], R0['Q'], R0['A']
    ref['D0'] = D0
    nP, nQ, nA = R0['n']
    rep_ranges = {}
    for k in sorted(rep_pax):
        _, rg, nxt = raw_block(nxt, f"Replication {k} (seed {k}): replications/{m['folder']}/"
                                    + ('  (identical to the single run)' if k == 1 else ''),
                               rep_pax[k], rep_q[k], rep_arr[k], orig)
        rep_ranges[k] = rg

    # hidden helper columns for the scatter chart (cycle time split by class; #N/A = not plotted)
    ws.cell(RAW_ROW + 2, hc, 'Chart helper (hidden): cycle time per class, #N/A for the other class').font = F_NOTE
    header(ws, RAW_ROW + 3, hc, ['CT Economy', 'CT Priority'])
    cls_col, ct_col = L(pc + 2), L(pc + 4)
    for i in range(nP):
        r = D0 + i
        ws.cell(r, hc, f'=IF({cls_col}{r}=1,{ct_col}{r},NA())').number_format = NUM3
        ws.cell(r, hc + 1, f'=IF({cls_col}{r}=2,{ct_col}{r},NA())').number_format = NUM3
    ws.column_dimensions[L(hc)].hidden = True
    ws.column_dimensions[L(hc + 1)].hidden = True

    # ----- left side -----
    ws.column_dimensions['A'].width = 36
    for j in range(2, 11):
        ws.column_dimensions[L(j)].width = 14
    ws.column_dimensions['K'].width = 3
    ws.column_dimensions['L'].width = 3
    ws['A1'].value, ws['A1'].font = m['title'], F_TITLE
    ws['A2'].value, ws['A2'].font = m['desc'], F_BASE
    note(ws, 'A3', 'Blue = value copied from JaamSim output (.cfg / .rep); black = Excel formula on the raw log '
                   'tables to the right (from column M): single run first, then replications 1 to 10 below it.')

    r = 5
    section(ws, f'A{r}', '1. System setup')
    header(ws, r + 1, 1, ['Station', 'Units', 'Service time (min)', '', 'Queue rule'])
    ws.merge_cells(start_row=r + 1, start_column=3, end_row=r + 1, end_column=4)
    ws.merge_cells(start_row=r + 1, start_column=5, end_row=r + 1, end_column=8)
    for i, st in enumerate(m.get('stations', STATIONS)):
        rr = r + 2 + i
        put(ws, f'A{rr}', st)
        put(ws, f'B{rr}', m['units'][i], F_INPUT)
        ref[f'units{i}'] = f'B{rr}'
        put(ws, f'C{rr}', m.get('service', SERVICE)[i])
        ws.merge_cells(f'C{rr}:D{rr}')
        put(ws, f'E{rr}', m['rules'][i])
        ws.merge_cells(f'E{rr}:H{rr}')
    note(ws, f'A{r + 8}', 'Arrivals: exponential inter-arrival, mean 12 s (5 pax/min); 70% Economy, 30% Priority. '
                          'Run length 240 min, seed 1. Source: problem statement and the .cfg file.')

    # KPIs
    r = 15
    section(ws, f'A{r}', '2. Single run results (seed 1, 240 min)')
    header(ws, r + 1, 1, ['KPI', 'Value', 'Unit', 'How it is computed'])
    ws.merge_cells(start_row=r + 1, start_column=4, end_row=r + 1, end_column=8)
    tw_avg = rep[(rep['class'] == 'Queue') & (rep.output == 'QueueLengthAverage')].value.sum()
    kpis = [
        ('arrived', 'Passengers arrived', f'=COUNT({A_(0)})', 'pax', 'COUNT of ArrivalLogger rows', INT),
        ('arr_eco', '   of which Economy', f'=COUNTIF({A_(2)},1)', 'pax', 'COUNTIF class = 1', INT),
        ('arr_prio', '   of which Priority', f'=COUNTIF({A_(2)},2)', 'pax', 'COUNTIF class = 2', INT),
        ('departed', 'Passengers reached the gate', f'=COUNT({P(0)})', 'pax', 'COUNT of PassengerLogger rows', INT),
        ('thru', 'Throughput', None, '%', 'Reached gate / arrived', PCT),
        ('ct', 'Mean cycle time, all', f'=AVERAGE({P(4)})', 'min', 'AVERAGE of cycle time', NUM2),
        ('ct_eco', 'Mean cycle time, Economy', f'=AVERAGEIF({P(2)},1,{P(4)})', 'min', 'AVERAGEIF class = 1', NUM2),
        ('ct_prio', 'Mean cycle time, Priority', f'=AVERAGEIF({P(2)},2,{P(4)})', 'min', 'AVERAGEIF class = 2', NUM2),
        ('ct_p90', '90th percentile cycle time', f'=PERCENTILE({P(4)},0.9)', 'min', 'PERCENTILE 0.9', NUM2),
        ('ct_max', 'Max cycle time', f'=MAX({P(4)})', 'min', 'MAX of cycle time', NUM2),
        ('q_total', 'Total average queue (5 queues)', tw_avg, 'pax',
         'Sum of time-weighted QueueLengthAverage in the .rep file', NUM2),
    ]
    for i, (k, name, f, unit, how, fmt) in enumerate(kpis):
        rr = r + 2 + i
        ref[k] = f'B{rr}'
        put(ws, f'A{rr}', name)
        if k == 'thru':
            f = f'={ref["departed"]}/{ref["arrived"]}'
        put(ws, f'B{rr}', f, F_INPUT if k == 'q_total' else F_BASE, fmt,
            fill=FILL_KEY if k in ('ct', 'thru', 'q_total') else None)
        put(ws, f'C{rr}', unit)
        put(ws, f'D{rr}', how)
        ws.merge_cells(f'D{rr}:H{rr}')

    # stage breakdown
    r = r + 2 + len(kpis) + 1
    section(ws, f'A{r}', 'Where the time goes: mean time per stage (min)')
    header(ws, r + 1, 1, ['Stage', 'Economy', 'Priority', 'All'])
    st0 = r + 2
    ref['ci_stage_row'] = st0 + 1
    for i, s in enumerate(STAGES):
        rr = st0 + i
        put(ws, f'A{rr}', s.replace(' (min)', ''))
        put(ws, f'B{rr}', f'=AVERAGEIF({P(2)},1,{P(5 + i)})', fmt=NUM2)
        put(ws, f'C{rr}', f'=AVERAGEIF({P(2)},2,{P(5 + i)})', fmt=NUM2)
        put(ws, f'D{rr}', f'=AVERAGE({P(5 + i)})', fmt=NUM2)
    rr = st0 + len(STAGES)
    put(ws, f'A{rr}', 'Total = cycle time', F_BOLD, fill=FILL_SUB)
    for c in 'BCD':
        put(ws, f'{c}{rr}', f'=SUM({c}{st0}:{c}{rr - 1})', F_BOLD, NUM2, FILL_SUB)
    stage_rows = (st0, rr - 1)

    # queues
    r = rr + 2
    section(ws, f'A{r}', 'Queues')
    header(ws, r + 1, 1, ['Queue', 'Avg (1-min samples)', 'Max (1-min samples)', 'Time-weighted avg (.rep)',
                          'Max (.rep)'])
    q0 = r + 2
    for i, qn in enumerate(QUEUES):
        rr = q0 + i
        g = lambda out: rep[(rep.object == qn) & (rep.output == out)].value.sum()
        put(ws, f'A{rr}', qn)
        put(ws, f'B{rr}', f'=AVERAGE({Q(1 + i)})', fmt=NUM2)
        put(ws, f'C{rr}', f'=MAX({Q(1 + i)})', fmt=INT)
        put(ws, f'D{rr}', g('QueueLengthAverage'), F_INPUT, NUM2)
        put(ws, f'E{rr}', g('QueueLengthMaximum'), F_INPUT, INT)
        ref[f'qmax{i}'] = f'E{rr}'
    rr = q0 + len(QUEUES)
    put(ws, f'A{rr}', 'Total', F_BOLD, fill=FILL_SUB)
    for c in 'BD':
        put(ws, f'{c}{rr}', f'=SUM({c}{q0}:{c}{rr - 1})', F_BOLD, NUM2, FILL_SUB)
    for c in 'CE':
        put(ws, f'{c}{rr}', '', fill=FILL_SUB)

    # utilisation
    r = rr + 2
    section(ws, f'A{r}', 'Server utilisation (mean over the units of each station, from .rep)')
    header(ws, r + 1, 1, ['Station', 'Units', 'Utilisation'])
    u0 = r + 2
    srv = rep[(rep['class'] == 'Server') & (rep.output == 'Utilisation')]
    for i, (st, pat) in enumerate(zip(m.get('stations', STATIONS), STATION_PATTERN)):
        rr = u0 + i
        put(ws, f'A{rr}', st)
        put(ws, f'B{rr}', f'={ref[f"units{i}"]}', fmt=INT)
        put(ws, f'C{rr}', float(srv[srv.object.str.fullmatch(pat)].value.mean()), F_INPUT, PCT)
        ref[f'util{i}'] = f'C{rr}'

    # ----- charts -----
    r = u0 + len(STATIONS) + 2
    section(ws, f'A{r}', 'Charts (single run)')
    c1 = ScatterChart()
    xq = Reference(ws, min_col=qc, min_row=D0, max_row=D0 + nQ - 1)
    for j in range(5):
        s = Series(Reference(ws, min_col=qc + 1 + j, min_row=RAW_ROW + 3, max_row=D0 + nQ - 1), xq,
                   title_from_data=True)
        s.marker.symbol = 'none'
        s.smooth = False
        c1.series.append(s)
    paint(c1, QCOL, line=True)
    tidy(c1, 'Queue length over time', 'Simulation time (min)', 'Passengers in queue')
    c1.x_axis.scaling.min, c1.x_axis.scaling.max = 0, 240
    c1.y_axis.scaling.min = 0
    ws.add_chart(c1, f'A{r + 1}')

    c2 = ScatterChart()
    xp = Reference(ws, min_col=pc, min_row=D0, max_row=D0 + nP - 1)
    for j, color in ((0, '2A78D6'), (1, 'EB6834')):
        s = Series(Reference(ws, min_col=hc + j, min_row=D0, max_row=D0 + nP - 1), xp,
                   title=['Economy', 'Priority'][j])
        s.marker.symbol = 'circle'
        s.marker.size = 3
        s.marker.graphicalProperties.solidFill = color
        s.marker.graphicalProperties.line.solidFill = color
        s.graphicalProperties.line.noFill = True
        c2.series.append(s)
    c2.visible_cells_only = False
    tidy(c2, 'Cycle time of each passenger', 'Time the passenger reached the gate (min)', 'Cycle time (min)')
    c2.x_axis.scaling.min, c2.x_axis.scaling.max = 0, 240
    c2.y_axis.scaling.min = 0
    ws.add_chart(c2, f'F{r + 1}')

    c3 = BarChart()
    c3.type, c3.grouping, c3.overlap = 'bar', 'stacked', 100
    data = Reference(ws, min_col=1, max_col=3, min_row=stage_rows[0], max_row=stage_rows[1])
    c3.add_data(data, from_rows=True, titles_from_data=True)
    c3.set_categories(Reference(ws, min_col=2, max_col=3, min_row=stage_rows[0] - 1))
    paint(c3, QCOL + ['C9A227'])
    tidy(c3, 'Mean time per stage by class', None, 'Minutes')
    ws.add_chart(c3, f'A{r + 17}')

    c4 = ScatterChart()
    for j, color in ((6, '2A78D6'), (7, '1BAF7A')):
        s = Series(Reference(ws, min_col=qc + j, min_row=RAW_ROW + 3, max_row=D0 + nQ - 1), xq,
                   title_from_data=True)
        s.marker.symbol = 'none'
        s.graphicalProperties.line.solidFill = color
        c4.series.append(s)
    tidy(c4, 'Cumulative arrivals vs passengers reaching the gate', 'Simulation time (min)', 'Passengers')
    c4.x_axis.scaling.min, c4.x_axis.scaling.max = 0, 240
    c4.y_axis.scaling.min = 0
    ws.add_chart(c4, f'F{r + 17}')

    # ----- replications -----
    r = r + 34
    section(ws, f'A{r}', '3. Replications (10 independent runs, seed = replication number)')
    note(ws, f'A{r + 1}', 'Formulas on the raw replication tables to the right (replications/ logs: cfg + '
                          'NumberOfReplications 10, GlobalSubstreamSeed = ReplicationNumber). Queue columns in blue come '
                          'from the .rep file. Replication i uses the same random numbers in A, B and C.')
    cols = [('Rep', 'Rep', '0', 1), ('Arrived', 'Arrived', INT, 1), ('Reached gate', 'Departed', INT, 1),
            ('Throughput', 'Throughput %', PCT, 0.01), ('Mean CT all (min)', 'CT all (min)', NUM2, 1),
            ('Mean CT Economy (min)', 'CT Economy (min)', NUM2, 1),
            ('Mean CT Priority (min)', 'CT Priority (min)', NUM2, 1),
            ('Total avg queue (pax)', 'Total avg queue (pax)', NUM2, 1),
            ('Max Eco check-in queue', 'Max Eco check-in queue', INT, 1)]
    header(ws, r + 2, 1, [c[0] for c in cols])
    r0 = r + 3
    for i, k in enumerate(sorted(rep_ranges)):
        rg, rr = rep_ranges[k], r0 + i
        R = rep_rep[rep_rep.rep == k]
        g = lambda obj, out: R[(R.object == obj) & (R.output == out)].value.sum()
        vals = [k, f"=COUNT({rg['A'](0)})", f"=COUNT({rg['P'](0)})", f'=C{rr}/B{rr}',
                f"=AVERAGE({rg['P'](4)})", f"=AVERAGEIF({rg['P'](2)},1,{rg['P'](4)})",
                f"=AVERAGEIF({rg['P'](2)},2,{rg['P'](4)})",
                R[(R['class'] == 'Queue') & (R.output == 'QueueLengthAverage')].value.sum(),
                g('EcoCheckInQueue', 'QueueLengthMaximum')]
        for j, v in enumerate(vals):
            put(ws, f'{L(1 + j)}{rr}', v, F_INPUT if j in (7, 8) else F_BASE, cols[j][2])
    d = rep_ranges
    r1 = r0 + len(d) - 1
    ref['rep_rows'] = (r0, r1)
    stats_rows = [('Mean', 'AVERAGE({rng})'), ('Std. deviation', 'STDEV({rng})'),
                  ('95% CI half-width (±)', 'TINV(0.05,COUNT({rng})-1)*STDEV({rng})/SQRT(COUNT({rng}))'),
                  ('95% CI lower', None), ('95% CI upper', None),
                  ('Replications needed for ±5% (n*)', None)]
    rs = r1 + 1
    for i, (name, f) in enumerate(stats_rows):
        rr = rs + i
        put(ws, f'A{rr}', name, F_BOLD, fill=FILL_SUB)
        for j in range(1, len(cols)):
            c = L(1 + j)
            rng = f'{c}{r0}:{c}{r1}'
            if name == '95% CI lower':
                f2 = f'={c}{rs}-{c}{rs + 2}'
            elif name == '95% CI upper':
                f2 = f'={c}{rs}+{c}{rs + 2}'
            elif name.startswith('Replications'):
                f2 = f'=ROUNDUP(COUNT({rng})*({c}{rs + 2}/(0.05*ABS({c}{rs})))^2,0)'
            else:
                f2 = '=' + f.format(rng=rng)
            put(ws, f'{c}{rr}', f2, F_BOLD, '0' if name.startswith('Replications') else cols[j][2], FILL_SUB)
        ref[['rep_mean', 'rep_sd', 'rep_h', 'rep_lo', 'rep_hi', 'rep_n'][i]] = rs + i
    ref['rep_cols'] = {c[1]: L(1 + j) for j, c in enumerate(cols)}
    rr = rs + len(stats_rows)
    put(ws, f'A{rr}', 'Check: replication 1 = single run above?', border=False)
    ws[f'B{rr}'].value = f'=IF(ABS(E{r0}-{ref["ct"]})<0.000001,"Yes","No")'
    ws[f'B{rr}'].font = F_BOLD
    note(ws, f'A{rr + 1}', 'n* = ceil(n x (h / h*)^2) with h* = 5% of the mean. For B and C queues (mean about 4 pax) '
                           '5% is only 0.2 pax; a target of ±1 pax is already met with 10 replications.')

    c5 = BarChart()
    c5.type, c5.grouping = 'col', 'clustered'
    c5.add_data(Reference(ws, min_col=6, max_col=7, min_row=r + 2, max_row=r1), titles_from_data=True)
    c5.set_categories(Reference(ws, min_col=1, min_row=r0, max_row=r1))
    paint(c5, [ECO, PRIO])
    tidy(c5, 'Mean cycle time per replication', 'Replication', 'Minutes', w=20, y_fmt='0.0')
    ws.add_chart(c5, f'A{rr + 3}')

    ws.freeze_panes = None
    ws.sheet_view.zoomScale = 90
    for row in ws.iter_rows(min_row=1, max_row=3):
        for c in row:
            c.border = Border()
    CELLS[key] = ref
    return ws


def build_rationale():
    ws = wb.create_sheet('Proposal Rationale', 1)
    ws.column_dimensions['A'].width = 30
    for j, w in zip(range(2, 12), [12, 10, 10, 10, 12, 12, 12, 12, 12, 12]):
        ws.column_dimensions[L(j)].width = w
    ws['A1'].value, ws['A1'].font = 'Why Proposed 1 and Proposed 2', F_TITLE
    note(ws, 'A2', 'Blue = input from the problem statement or a group decision; green = link to another tab; '
                   'black = formula.')
    A = "'Model A'!"
    r = 4
    section(ws, f'A{r}', '1. What goes wrong in the existing system (Model A, single run)')
    header(ws, r + 1, 1, ['Symptom', 'Value', 'Meaning'])
    ws.merge_cells(start_row=r + 1, start_column=3, end_row=r + 1, end_column=10)
    rows = [
        ('Throughput', f'={A}{CELLS["A"]["thru"]}', PCT, 'Only this share of arrivals reaches the gate in 4 hours.'),
        ('Mean cycle time, all (min)', f'={A}{CELLS["A"]["ct"]}', NUM2,
         'And this only counts passengers who finished; the rest are still queuing.'),
        ('Total average queue (pax)', f'={A}{CELLS["A"]["q_total"]}', NUM2, 'Queues never clear.'),
        ('Max Economy check-in queue (pax)', f'={A}{CELLS["A"]["qmax0"]}', INT,
         'Check-in is the first and largest bottleneck.'),
        ('Utilisation, Economy check-in', f'={A}{CELLS["A"]["util0"]}', PCT, 'The desk never rests.'),
        ('Utilisation, Priority check-in', f'={A}{CELLS["A"]["util1"]}', PCT, 'Same for Priority.'),
    ]
    for i, (name, f, fmt, mean) in enumerate(rows):
        rr = r + 2 + i
        put(ws, f'A{rr}', name)
        put(ws, f'B{rr}', f, F_LINK, fmt)
        put(ws, f'C{rr}', mean)
        ws.merge_cells(f'C{rr}:J{rr}')
    note(ws, f'A{r + 9}', 'Downstream stations look idle in Model A only because check-in starves them. '
                          'The offered load below shows they are also too small for the real demand.')

    r = 15
    section(ws, f'A{r}', '2. Proposed 1: size every station for the demand (design utilisation <= 85%)')
    put(ws, f'A{r + 1}', 'Mean inter-arrival time (s)', border=True)
    put(ws, f'B{r + 1}', 12, F_INPUT)
    put(ws, f'A{r + 2}', 'Arrival rate (pax/min)')
    put(ws, f'B{r + 2}', f'=60/B{r + 1}', fmt=NUM2)
    put(ws, f'A{r + 3}', 'Economy share')
    put(ws, f'B{r + 3}', 0.7, F_INPUT, '0%')
    put(ws, f'A{r + 4}', 'Priority share')
    put(ws, f'B{r + 4}', f'=1-B{r + 3}', fmt='0%')
    put(ws, f'A{r + 5}', 'Target utilisation (group decision)')
    put(ws, f'B{r + 5}', 0.85, F_INPUT, '0%', FILL_KEY)
    lam, eco, prio, rho = f'$B${r + 2}', f'$B${r + 3}', f'$B${r + 4}', f'$B${r + 5}'

    t = r + 7
    RAT.update(ia=f'B{r + 1}', lam=f'B{r + 2}', eco=f'B{r + 3}', rho=f'B{r + 5}', eco_row=t + 1)
    header(ws, t, 1, ['Station', 'Share served', 'Min', 'Mode', 'Max', 'Mean service E[S] (min)',
                      'Arrival rate λ (pax/min)', 'Offered load λ·E[S]', 'Units needed ceil(load/ρ)',
                      'Units in A', 'Units in B and C'])
    spec = [('Economy check-in desks', eco, (1.5, 2.5, 4.5)), ('Priority check-in desks', prio, (1.0, 1.5, 2.5)),
            ('Regular security lanes', eco, (0.8, 1.2, 2.0)), ('Priority security lanes', prio, (0.8, 1.2, 2.0)),
            ('Boarding gates', None, None)]
    for i, (name, share, tri) in enumerate(spec):
        rr = t + 1 + i
        put(ws, f'A{rr}', name)
        put(ws, f'B{rr}', f'={share}' if share else 1, F_BASE if share else F_INPUT, '0%')
        if tri:
            for j, v in enumerate(tri):
                put(ws, f'{L(3 + j)}{rr}', v, F_INPUT, '0.0')
            put(ws, f'F{rr}', f'=(C{rr}+D{rr}+E{rr})/3', fmt=NUM3)
        else:
            for c in 'CDE':
                put(ws, f'{c}{rr}', '-', align=Alignment(horizontal='center'))
            put(ws, f'F{rr}', 0.4, F_INPUT, NUM3)
            ws[f'F{rr}'].comment = Comment('Exponential with mean 0.4 min (problem statement).', 'FP')
        put(ws, f'G{rr}', f'={lam}*B{rr}', fmt=NUM2)
        put(ws, f'H{rr}', f'=G{rr}*F{rr}', fmt=NUM2)
        put(ws, f'I{rr}', f'=ROUNDUP(H{rr}/{rho},0)', F_BOLD, '0', FILL_KEY)
        put(ws, f'J{rr}', f"='Model A'!{CELLS['A'][f'units{i}']}", F_LINK, '0')
        put(ws, f'K{rr}', f"='Model B'!{CELLS['B'][f'units{i}']}", F_LINK, '0')
    note(ws, f'A{t + 7}', 'Offered load = average number of busy servers needed. In A it is at or above the units available at '
                          'check-in, security and the gates, so queues grow without limit. Triangular mean = '
                          '(min + mode + max) / 3.')

    r = t + 9
    section(ws, f'A{r}', '3. Proposed 2: same servers, pooled, Priority served first')
    B_ = "'Model B'!"
    header(ws, r + 1, 1, ['Observation in Proposed 1', 'Value', 'Why it matters'])
    ws.merge_cells(start_row=r + 1, start_column=3, end_row=r + 1, end_column=10)
    rows = [
        ('Check-in wait + service, Economy (min)', f'={B_}B{CELLS["B"]["ci_stage_row"]}', NUM2,
         'Economy service takes 2.83 min on average; with 12 desks the wait is short.'),
        ('Check-in wait + service, Priority (min)', f'={B_}C{CELLS["B"]["ci_stage_row"]}', NUM2,
         'Priority service is only 1.67 min, yet the total is higher: 3 desks at ~86% form a queue.'),
        ('Mean cycle time, Priority (min)', f'={B_}{CELLS["B"]["ct_prio"]}', NUM2,
         'So fast-track passengers are not faster than Economy, and capacity is split into two pools.'),
    ]
    for i, (name, f, fmt, why) in enumerate(rows):
        rr = r + 2 + i
        put(ws, f'A{rr}', name)
        put(ws, f'B{rr}', f, F_LINK, fmt)
        put(ws, f'C{rr}', why)
        ws.merge_cells(f'C{rr}:J{rr}')
    rr = r + 6
    texts = [
        ('Rule', 'All 15 check-in desks and all 9 security lanes serve both classes. A free desk or lane takes the '
                 'next Priority passenger first, otherwise the next Economy passenger. Service time follows the class.'),
        ('Cost', 'No extra desks, lanes or staff compared with Proposed 1; only the queue rule changes.'),
        ('Hypothesis', 'Pooling leaves no desk idle while someone waits, and serving the shorter Priority jobs first '
                       'lowers the average wait: Priority clearly faster, Economy about the same, overall better.'),
    ]
    for i, (k, v) in enumerate(texts):
        put(ws, f'A{rr + i}', k, F_BOLD)
        put(ws, f'B{rr + i}', v, align=WRAP)
        ws.merge_cells(f'B{rr + i}:K{rr + i}')
        ws.row_dimensions[rr + i].height = 28

    r = rr + 4
    section(ws, f'A{r}', '4. Design summary')
    header(ws, r + 1, 1, ['Station', 'A - Existing', 'B - Proposed 1', 'C - Proposed 2'])
    for i, st in enumerate(STATIONS):
        rr = r + 2 + i
        put(ws, f'A{rr}', st)
        for j, k in enumerate('ABC'):
            put(ws, f'{L(2 + j)}{rr}', f"='{MODELS[k]['sheet']}'!{CELLS[k][f'units{i}']}", F_LINK, '0')
    rr = r + 2 + len(STATIONS)
    put(ws, f'A{rr}', 'Queue rule')
    for j, v in enumerate(['Dedicated', 'Dedicated', 'Pooled, Priority first']):
        put(ws, f'{L(2 + j)}{rr}', v)
    ws.sheet_view.zoomScale = 90


def build_conclusion():
    ws = wb.create_sheet('Conclusion')
    ws.column_dimensions['A'].width = 34
    for j in range(2, 12):
        ws.column_dimensions[L(j)].width = 14
    ws['A1'].value, ws['A1'].font = 'Conclusion: comparison of A, B and C', F_TITLE
    note(ws, 'A2', 'Green = link to a model tab; black = formula. Every number recalculates from the model tabs.')
    sh = {k: f"'{MODELS[k]['sheet']}'!" for k in 'ABC'}

    r = 4
    section(ws, f'A{r}', '1. Single run (seed 1)')
    header(ws, r + 1, 1, ['KPI', 'A - Existing', 'B - Proposed 1', 'C - Proposed 2', 'Better of B / C'])
    rows = [('Throughput', 'thru', PCT, 'high'), ('Mean cycle time, all (min)', 'ct', NUM2, 'low'),
            ('Mean cycle time, Economy (min)', 'ct_eco', NUM2, 'low'),
            ('Mean cycle time, Priority (min)', 'ct_prio', NUM2, 'low'),
            ('90th percentile cycle time (min)', 'ct_p90', NUM2, 'low'),
            ('Total average queue (pax)', 'q_total', NUM2, 'low'),
            ('Max Economy check-in queue (pax)', 'qmax0', INT, 'low'),
            ('Max Priority check-in queue (pax)', 'qmax1', INT, 'low'),
            ('Utilisation, Economy check-in', 'util0', PCT, None),
            ('Utilisation, Priority check-in', 'util1', PCT, None),
            ('Utilisation, Regular security', 'util2', PCT, None),
            ('Utilisation, Priority security', 'util3', PCT, None),
            ('Utilisation, Boarding gates', 'util4', PCT, None)]
    s0 = r + 2
    for i, (name, k, fmt, better) in enumerate(rows):
        rr = s0 + i
        put(ws, f'A{rr}', name)
        for j, mk in enumerate('ABC'):
            put(ws, f'{L(2 + j)}{rr}', f'={sh[mk]}{CELLS[mk][k]}', F_LINK, fmt)
        if better:
            op = '<' if better == 'low' else '>'
            put(ws, f'E{rr}', f'=IF(C{rr}=D{rr},"Tie",IF(C{rr}{op}D{rr},"B","C"))',
                align=Alignment(horizontal='center'))
        else:
            put(ws, f'E{rr}', '-', align=Alignment(horizontal='center'))
    single_ct = s0 + 1

    # chart: single run CT by class
    cd = s0 + len(rows) + 1
    note(ws, f'A{cd}', 'Chart data (single run):')
    header(ws, cd + 1, 1, ['Model', 'Economy', 'Priority'])
    for j, mk in enumerate('ABC'):
        rr = cd + 2 + j
        put(ws, f'A{rr}', MODELS[mk]['label'])
        put(ws, f'B{rr}', f'={L(2 + j)}{s0 + 2}', fmt=NUM2)
        put(ws, f'C{rr}', f'={L(2 + j)}{s0 + 3}', fmt=NUM2)
    ch = BarChart()
    ch.type, ch.grouping = 'col', 'clustered'
    ch.add_data(Reference(ws, min_col=2, max_col=3, min_row=cd + 1, max_row=cd + 4), titles_from_data=True)
    ch.set_categories(Reference(ws, min_col=1, min_row=cd + 2, max_row=cd + 4))
    paint(ch, [ECO, PRIO])
    tidy(ch, 'Mean cycle time by class (single run)', None, 'Minutes', w=14, h=7.6)
    ws.add_chart(ch, 'G4')

    # ----- 95% CI -----
    r = cd + 7
    section(ws, f'A{r}', '2. 10 replications: mean and 95% confidence interval')
    header(ws, r + 1, 1, ['KPI', 'Model', 'Mean', '± 95% CI', 'Lower', 'Upper'])
    kp = [('Throughput', 'Throughput %', PCT), ('Mean cycle time, all (min)', 'CT all (min)', NUM2),
          ('Mean cycle time, Economy (min)', 'CT Economy (min)', NUM2),
          ('Mean cycle time, Priority (min)', 'CT Priority (min)', NUM2),
          ('Total average queue (pax)', 'Total avg queue (pax)', NUM2)]
    rr = r + 2
    ci_ref = {}
    for name, src, fmt in kp:
        for mk in 'ABC':
            c = CELLS[mk]['rep_cols'][src]
            put(ws, f'A{rr}', name)
            put(ws, f'B{rr}', MODELS[mk]['label'])
            put(ws, f'C{rr}', f'={sh[mk]}{c}{CELLS[mk]["rep_mean"]}', F_LINK, fmt)
            put(ws, f'D{rr}', f'={sh[mk]}{c}{CELLS[mk]["rep_h"]}', F_LINK, fmt)
            put(ws, f'E{rr}', f'=C{rr}-D{rr}', fmt=fmt)
            put(ws, f'F{rr}', f'=C{rr}+D{rr}', fmt=fmt)
            ci_ref[(src, mk)] = rr
            rr += 1
    note(ws, f'A{rr}', 'CI = mean ± t(0.975, 9) x s / sqrt(10), one value per replication. '
                       'A does not overlap with B or C on any KPI.')

    # chart data with error bars
    cd2 = rr + 2
    note(ws, f'A{cd2}', 'Chart data (10 replications):')
    header(ws, cd2 + 1, 1, ['Model', 'Economy', 'Priority', '± Economy', '± Priority'])
    for j, mk in enumerate('ABC'):
        r2 = cd2 + 2 + j
        put(ws, f'A{r2}', MODELS[mk]['label'])
        put(ws, f'B{r2}', f'=C{ci_ref[("CT Economy (min)", mk)]}', fmt=NUM2)
        put(ws, f'C{r2}', f'=C{ci_ref[("CT Priority (min)", mk)]}', fmt=NUM2)
        put(ws, f'D{r2}', f'=D{ci_ref[("CT Economy (min)", mk)]}', fmt=NUM2)
        put(ws, f'E{r2}', f'=D{ci_ref[("CT Priority (min)", mk)]}', fmt=NUM2)
    ch2 = BarChart()
    ch2.type, ch2.grouping = 'col', 'clustered'
    ch2.add_data(Reference(ws, min_col=2, max_col=3, min_row=cd2 + 1, max_row=cd2 + 4), titles_from_data=True)
    ch2.set_categories(Reference(ws, min_col=1, min_row=cd2 + 2, max_row=cd2 + 4))
    for s, col in zip(ch2.series, 'DE'):
        rng = f"'Conclusion'!${col}${cd2 + 2}:${col}${cd2 + 4}"
        s.errBars = ErrorBars(errDir='y', errBarType='both', errValType='cust', noEndCap=False,
                              plus=NumDataSource(numRef=NumRef(f=rng)),
                              minus=NumDataSource(numRef=NumRef(f=rng)))
    paint(ch2, [ECO, PRIO])
    tidy(ch2, 'Mean cycle time with 95% CI (10 replications)', None, 'Minutes', w=14, h=7.6)
    ws.add_chart(ch2, f'G{r}')

    # ----- paired t-test -----
    r = cd2 + 7
    section(ws, f'A{r}', '3. Paired t-test between systems (10 replications, Bonferroni: 3 comparisons, 98.3% CI)')
    note(ws, f'A{r + 1}', 'Replication i uses the same random numbers in every model, so the test uses the difference '
                          'per replication (helper columns from M). CI not containing 0 = significant difference.')
    put(ws, f'A{r + 2}', 'Overall significance level α', border=True)
    put(ws, f'B{r + 2}', 0.05, F_INPUT, '0.00')
    put(ws, f'C{r + 2}', 'Comparisons', border=True)
    put(ws, f'D{r + 2}', 3, F_INPUT, '0')
    alpha = f'($B${r + 2}/$D${r + 2})'
    hdr = r + 3
    header(ws, hdr, 1, ['KPI', 'Comparison', 'Mean difference', 'Std. deviation', '± 98.3% CI', 'Lower', 'Upper',
                        't statistic', 'p-value', 'Better', 'Better when'])
    pairs = [('A', 'B'), ('A', 'C'), ('B', 'C')]
    kp2 = [('Mean cycle time, all (min)', 'CT all (min)', NUM3, 'low'),
           ('Mean cycle time, Economy (min)', 'CT Economy (min)', NUM3, 'low'),
           ('Mean cycle time, Priority (min)', 'CT Priority (min)', NUM3, 'low'),
           ('Total average queue (pax)', 'Total avg queue (pax)', NUM3, 'low'),
           ('Throughput', 'Throughput %', '0.00%', 'high')]
    HC = 13  # helper block from column M
    section(ws, f'{L(HC)}{r}', 'Helper: difference per replication (first − second)')
    ws.cell(hdr, HC, 'Rep').font = F_HEAD
    ws.cell(hdr, HC).fill = FILL_HEAD
    for i in range(10):
        ws.cell(hdr + 1 + i, HC, i + 1).font = F_BASE
    rr = hdr + 1
    hcol = HC + 1
    for name, src, fmt, better in kp2:
        for a, b in pairs:
            col = L(hcol)
            c_ = ws.cell(hdr, hcol, f'{src}: {a} − {b}')
            c_.font, c_.fill = F_HEAD, FILL_HEAD
            c_.alignment = Alignment(wrap_text=True)
            ws.column_dimensions[col].width = 13
            ca, cb = CELLS[a]['rep_cols'][src], CELLS[b]['rep_cols'][src]
            ra0, rb0 = CELLS[a]['rep_rows'][0], CELLS[b]['rep_rows'][0]
            for i in range(10):
                x = ws.cell(hdr + 1 + i, hcol, f'={sh[a]}{ca}{ra0 + i}-{sh[b]}{cb}{rb0 + i}')
                x.font, x.number_format = F_LINK, fmt
            rng = f'{col}{hdr + 1}:{col}{hdr + 10}'
            put(ws, f'A{rr}', name)
            put(ws, f'B{rr}', f'{a} − {b}', align=Alignment(horizontal='center'))
            put(ws, f'C{rr}', f'=AVERAGE({rng})', fmt=fmt)
            put(ws, f'D{rr}', f'=STDEV({rng})', fmt=fmt)
            put(ws, f'E{rr}', f'=TINV({alpha},COUNT({rng})-1)*D{rr}/SQRT(COUNT({rng}))', fmt=fmt)
            put(ws, f'F{rr}', f'=C{rr}-E{rr}', fmt=fmt)
            put(ws, f'G{rr}', f'=C{rr}+E{rr}', fmt=fmt)
            put(ws, f'H{rr}', f'=C{rr}/(D{rr}/SQRT(COUNT({rng})))', fmt=NUM2)
            put(ws, f'I{rr}', f'=TDIST(ABS(H{rr}),COUNT({rng})-1,2)', fmt='0.0000')
            first, second = (f'"{a}"', f'"{b}"') if better == 'high' else (f'"{b}"', f'"{a}"')
            put(ws, f'J{rr}', f'=IF(F{rr}>0,{first},IF(G{rr}<0,{second},"No difference"))', F_BOLD,
                align=Alignment(horizontal='center'))
            put(ws, f'K{rr}', 'Lower' if better == 'low' else 'Higher', align=Alignment(horizontal='center'))
            if (a, b) == ('B', 'C') and src == 'CT all (min)':
                CONC.update(row=rr, col=col, hdr=hdr)
            if (a, b) == ('B', 'C'):
                for c in 'ABCDEFGHIJK':
                    ws[f'{c}{rr}'].fill = FILL_KEY
            rr += 1
            hcol += 1
    note(ws, f'A{rr}', 'Highlighted rows = Proposed 1 vs Proposed 2. p-value is the two-sided paired t-test; '
                       'compare it with α / 3 = 0.0167.')

    # ----- findings -----
    r = rr + 2
    section(ws, f'A{r}', '4. Findings and managerial recommendations')
    items = [
        ('Bottleneck', 'The existing terminal cannot handle the 4-hour peak: one check-in desk per class is busy about '
                       '99% of the time, queues grow all afternoon and fewer than one in five passengers reach the gate.'),
        ('Capacity', 'Security and the gates are also undersized (offered load at or above the units available), so every '
                     'station has to grow, not only check-in (see Proposal Rationale).'),
        ('Proposals', 'Both proposals solve the problem: mean cycle time drops from about 92 min to about 13 min, '
                      'the total average queue from about 470 to 2-4 passengers, and throughput rises above 93%.'),
        ('B vs C', 'Proposed 2 is significantly better than Proposed 1 on overall, Economy and Priority cycle time and '
                   'on total queue (paired t-test, 98.3% CI, section 3); throughput is the same.'),
        ('Recommendation', 'Adopt Proposed 2: the same 27 servers as Proposed 1 (12 + 3 desks, 6 + 3 lanes, 3 gates), '
                           'pooled, with Priority served first. No extra cost, and Priority becomes clearly faster.'),
        ('Watch point', 'Economy passengers give way to Priority, so the Economy check-in queue can peak a little higher; '
                        'monitor it during the peak.'),
    ]
    for i, (k, v) in enumerate(items):
        put(ws, f'A{r + 1 + i}', k, F_BOLD, align=Alignment(vertical='top'))
        put(ws, f'B{r + 1 + i}', v, align=WRAP)
        ws.merge_cells(f'B{r + 1 + i}:J{r + 1 + i}')
        ws.row_dimensions[r + 1 + i].height = 30
    ws.sheet_view.zoomScale = 90


def build_formulas():
    ws = wb.create_sheet('Formulas')
    for c, w in zip('ABCDEFG', [5, 30, 38, 40, 34, 24, 52]):
        ws.column_dimensions[c].width = w
    ws['A1'].value, ws['A1'].font = 'Formulas used in this workbook', F_TITLE
    note(ws, 'A2', 'Each value is a live formula on the other tabs, so the worked example always matches the data. '
                   'Example system: Proposed 1 (B), Economy check-in, unless stated otherwise.')
    PR, MA, MB, CO = "'Proposal Rationale'!", "'Model A'!", "'Model B'!", "'Conclusion'!"
    e = RAT['eco_row']
    b = CELLS['B']
    rep_col = b['rep_cols']['CT all (min)']
    rng = f"{MB}{rep_col}{b['rep_rows'][0]}:{rep_col}{b['rep_rows'][1]}"
    d0 = b['D0']
    crow, ccol, chdr = CONC['row'], CONC['col'], CONC['hdr']
    groups = [
        ('1. Input and capacity', [
            ('Arrival rate', 'λ = 60 / mean inter-arrival time (s)', '=60/inter_arrival_s', '12 s between arrivals',
             f'=60/{PR}{RAT["ia"]}', NUM2, 'Passengers per minute.'),
            ('Arrival rate per class', 'λ_k = p_k · λ', '=λ*share', 'Economy, 70% of passengers',
             f'={PR}{RAT["lam"]}*{PR}{RAT["eco"]}', NUM2, 'Passengers per minute in that class.'),
            ('Mean of Triangular(a, m, b)', 'E[S] = (a + m + b) / 3', '=(a+m+b)/3', 'Check-in Triangular(1.5, 2.5, 4.5)',
             f'=({PR}C{e}+{PR}D{e}+{PR}E{e})/3', NUM3, 'Mean service time (min).'),
            ('Mean of Exponential(μ)', 'E[S] = μ', '=0.4', 'Boarding gate Exponential(0.4)', 0.4, NUM3,
             'The parameter of the exponential is its mean.'),
            ('Offered load', 'a = λ_k · E[S]', '=λ_k*E[S]', 'Economy check-in',
             f'={PR}G{e}*{PR}F{e}', NUM2, 'Average number of servers that must be busy.'),
            ('Utilisation (theory)', 'ρ = λ_k · E[S] / c', '=a/c', 'Economy check-in with c = 12 desks (B)',
             f'={PR}H{e}/{MB}{b["units0"]}', PCT, 'Fraction of time a server is busy.'),
            ('Stability condition', 'ρ < 1', '=IF(ρ<1,"stable","unstable")', 'Economy check-in with c = 1 desk (A)',
             f'=IF({PR}H{e}/{MA}{CELLS["A"]["units0"]}<1,"Stable","Unstable (ρ = "&FIXED({PR}H{e}/{MA}{CELLS["A"]["units0"]},2)&")")',
             None, 'ρ ≥ 1 means the queue grows without limit, as in the existing system.'),
            ('Servers needed', 'c = ⌈ λ_k · E[S] / ρ_target ⌉', '=ROUNDUP(a/ρ_target,0)', 'Target utilisation 85%',
             f'=ROUNDUP({PR}H{e}/{PR}{RAT["rho"]},0)', '0', 'Smallest number of servers that keeps ρ ≤ target.'),
        ]),
        ('2. Output KPIs from the logs (single run)', [
            ('Cycle time of one passenger', 'CT_i = t_gate,i − t_arrive,i', '=Depart time − Arrive time',
             'First passenger in the Model B log', f'={MB}M{d0}-{MB}P{d0}', NUM2,
             'Same as the "Cycle time" column JaamSim logs.'),
            ('Mean cycle time', 'CT̄ = (1/N) · Σ CT_i', '=AVERAGE(cycle time column)', 'All passengers, Model B',
             f'={MB}{b["ct"]}', NUM2, 'Only passengers who reached the gate.'),
            ('Mean cycle time per class', 'CT̄_k = mean of CT_i with class = k', '=AVERAGEIF(class,1,cycle time)',
             'Economy, Model B', f'={MB}{b["ct_eco"]}', NUM2, 'Class 1 = Economy, 2 = Priority.'),
            ('Throughput', 'TH = N_gate / N_arrived', '=COUNT(passenger log)/COUNT(arrival log)', 'Model B',
             f'={MB}{b["thru"]}', PCT, 'Share of arrivals that reached the gate within 240 min.'),
            ('Time-weighted average queue', 'L̄q = (1/T) · ∫ Lq(t) dt', 'from .rep (QueueLengthAverage)',
             'Sum of the 5 queues, Model B', f'={MB}{b["q_total"]}', NUM2,
             'JaamSim integrates the queue length over time; the 1-min samples give an approximation.'),
            ('Utilisation (simulated)', 'ρ = busy time / (c · T)', 'from .rep (Utilisation)', 'Economy check-in, Model B',
             f'={MB}{b["util0"]}', PCT, 'Can differ from theory because of walking delays and random arrivals.'),
        ]),
        ('3. Replications: confidence interval (Model B, mean cycle time, n = 10)', [
            ('Sample mean', 'X̄ = (1/n) · Σ X_r', '=AVERAGE(X1:X10)', 'Mean of the 10 replication means',
             f'=AVERAGE({rng})', NUM3, 'One value per replication (replications are independent).'),
            ('Sample standard deviation', 's = √[ Σ (X_r − X̄)² / (n − 1) ]', '=STDEV(X1:X10)', '',
             f'=STDEV({rng})', NUM3, ''),
            ('t critical value', 't(1 − α/2, n − 1)', '=TINV(0.05, n-1)', 'α = 0.05, n − 1 = 9',
             f'=TINV(0.05,COUNT({rng})-1)', NUM3, 'TINV in Excel is two-sided.'),
            ('CI half-width', 'h = t(1 − α/2, n − 1) · s / √n', '=TINV(0.05,n-1)*s/SQRT(n)', '',
             '=F{r_t}*F{r_s}/SQRT(10)', NUM3, ''),
            ('95% confidence interval', '[X̄ − h , X̄ + h]', '=X̄-h and =X̄+h', '',
             '=FIXED(F{r_m}-F{r_h},2)&" to "&FIXED(F{r_m}+F{r_h},2)', None,
             'The true mean lies in this range with 95% confidence.'),
            ('Replications needed', 'n* = ⌈ n · (h / h*)² ⌉ ,  h* = 5% · X̄', '=ROUNDUP(n*(h/(0.05*X̄))^2,0)', '',
             '=ROUNDUP(10*(F{r_h}/(0.05*F{r_m}))^2,0)', '0', 'n* ≤ 10 means 10 replications are enough.'),
        ]),
        ('4. Comparing two systems: paired t-test (B vs C, mean cycle time)', [
            ('Difference per replication', 'D_r = X_B,r − X_C,r', '=B_r − C_r', 'Replication 1',
             f'={CO}{ccol}{chdr + 1}', NUM3, 'Paired because replication r uses the same random numbers in B and C.'),
            ('Mean difference', 'D̄ = (1/n) · Σ D_r', '=AVERAGE(D1:D10)', '', f'={CO}C{crow}', NUM3, ''),
            ('Std. deviation of differences', 's_D = √[ Σ (D_r − D̄)² / (n − 1) ]', '=STDEV(D1:D10)', '',
             f'={CO}D{crow}', NUM3, ''),
            ('Bonferroni significance level', 'α′ = α / k', '=0.05/3', 'k = 3 comparisons (A−B, A−C, B−C)',
             '=0.05/3', '0.0000', 'Keeps the overall confidence at least 95% (each CI is 98.3%).'),
            ('Paired CI half-width', 'h_D = t(1 − α′/2, n − 1) · s_D / √n', "=TINV(α',n-1)*s_D/SQRT(n)", '',
             '=TINV(F{r_a},9)*F{r_sd}/SQRT(10)', NUM3, ''),
            ('Paired CI', '[D̄ − h_D , D̄ + h_D]', '=D̄-h_D and =D̄+h_D', '',
             '=FIXED(F{r_d}-F{r_hd},3)&" to "&FIXED(F{r_d}+F{r_hd},3)', None,
             'If the CI contains 0, the two systems do not differ significantly.'),
            ('t statistic', 't₀ = D̄ / (s_D / √n)', '=D̄/(s_D/SQRT(n))', '', '=F{r_d}/(F{r_sd}/SQRT(10))', NUM3, ''),
            ('p-value (two-sided)', 'p = 2 · P(T_(n−1) > |t₀|)', '=TDIST(ABS(t0),n-1,2)', '',
             '=TDIST(ABS(F{r_t0}),9,2)', '0.0000', ''),
            ('Decision', 'significant if p < α′  (same as CI not containing 0)', '=IF(p<α′,...)', '',
             '=IF(F{r_p}<F{r_a},"Significant difference","No significant difference")', None, ''),
        ]),
    ]
    r = 4
    names = {}
    for title, items in groups:
        section(ws, f'A{r}', title)
        header(ws, r + 1, 1, ['#', 'Quantity', 'Formula', 'Excel', 'Example', 'Value', 'Meaning'])
        r += 2
        for name, math, xl, ex, val, fmt, mean in items:
            names[name] = r
            r += 1
        r += 1
    keys = {'r_m': 'Sample mean', 'r_s': 'Sample standard deviation', 'r_t': 't critical value',
            'r_h': 'CI half-width', 'r_d': 'Mean difference', 'r_sd': 'Std. deviation of differences',
            'r_a': 'Bonferroni significance level', 'r_hd': 'Paired CI half-width', 'r_t0': 't statistic',
            'r_p': 'p-value (two-sided)'}
    fill = {k: names[v] for k, v in keys.items()}
    n = 0
    for title, items in groups:
        for name, math, xl, ex, val, fmt, mean in items:
            rr = names[name]
            n += 1
            put(ws, f'A{rr}', n, align=Alignment(horizontal='center', vertical='top'))
            put(ws, f'B{rr}', name, F_BOLD, align=WRAP)
            put(ws, f'C{rr}', math, Font(name='Cambria', size=11), align=WRAP)
            put(ws, f'D{rr}', xl, Font(name='Consolas', size=9), align=WRAP)
            ws[f'D{rr}'].data_type = 's'  # show the formula as text, do not evaluate it
            put(ws, f'E{rr}', ex, align=WRAP)
            v = val.format(**fill) if isinstance(val, str) else val
            put(ws, f'F{rr}', v, F_INPUT if isinstance(val, float) else F_LINK if '!' in str(v) else F_BOLD,
                fmt, FILL_KEY, align=Alignment(horizontal='right', vertical='top'))
            put(ws, f'G{rr}', mean, F_NOTE, align=WRAP)
            ws.row_dimensions[rr].height = 30
    ws.sheet_view.zoomScale = 90


for k in 'ABC':
    build_model_sheet(k)
build_rationale()
build_conclusion()
build_formulas()
wb.move_sheet('Proposal Rationale', offset=1 - wb.sheetnames.index('Proposal Rationale'))
for ws in wb.worksheets:
    ws.sheet_properties.tabColor = NAVY
wb.active = 0
os.makedirs(os.path.dirname(OUT), exist_ok=True)
wb.save(OUT)
print('saved', OUT, wb.sheetnames)
