# =====================================================================
# GRAVEYARD MANAGEMENT DASHBOARD - one script, two ways to run it
#
# A) POWER BI DESKTOP (Python visual)
#    1. Add a Python visual to the page and resize it to cover the page.
#    2. In the Values well, tick ALL columns of the table Burials
#       (BurialID must be included so that no rows are merged;
#       BurialDate must be a plain date, not a Date Hierarchy).
#    3. Select everything in the script editor, paste this whole script,
#       then click the Run icon in the editor title bar.
#
# B) STANDALONE PYTHON (creates the PNG file)
#    pip install pandas matplotlib openpyxl
#    Put Graveyard_Burial_Dataset.xlsx next to this file, then run:
#    python graveyard_dashboard_powerbi.py
# =====================================================================
import numpy as np
import pandas as pd
import matplotlib

IN_POWERBI = 'dataset' in globals()          # Power BI supplies a DataFrame called "dataset"
if not IN_POWERBI:
    matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib import font_manager as fm
from matplotlib.ticker import MaxNLocator
from matplotlib.patches import FancyBboxPatch, Rectangle, Wedge, Polygon

EXCEL_PATH = 'Graveyard_Burial_Dataset.xlsx'     # used only when running standalone
PNG_PATH = 'Graveyard_Dashboard.png'             # used only when running standalone
PARTIAL_YEAR = '2026'                            # the data stop at 30 Nov 2026
PARTIAL_QUARTER = '2026Q4'

REQUIRED = ['BurialID', 'BurialDate', 'Graveyard', 'PlotType', 'Gender', 'AgeAtDeath',
            'CauseOfDeath', 'DaysToBurial', 'BurialFee', 'AmountPaid']

# ---------------------------------------------------------------- palette
BG, DARK, TEAL, GREEN, SAGE, MIST, GOLD = '#EEF1EE', '#2F3E46', '#354F52', '#52796F', '#84A98C', '#CAD2C5', '#C9A227'
GRAY, BORDER, GRID = '#5B6770', '#D5DBD5', '#E6EAE6'
PLOT_COLORS = {'Standard Grave': DARK, 'Memorial Niche': GREEN, 'Family Plot': SAGE, 'Premium Plot': GOLD}
AGE_GROUPS = ['0-17', '18-39', '40-59', '60-79', '80+']
W, H = 1920, 1080                                # design size in "pixels"


# ---------------------------------------------------------------- fonts and sizes
def pick_font():
    """Use Calibri (or its look-alike Carlito) when available, otherwise a safe fallback."""
    for name, scale in (('Calibri', 1.0), ('Carlito', 1.0), ('Segoe UI', 0.93), ('Arial', 0.90),
                        ('Liberation Sans', 0.90)):
        try:
            fm.findfont(fm.FontProperties(family=name), fallback_to_default=False)
            return name, scale
        except Exception:
            continue
    return 'DejaVu Sans', 0.84


FONT, FONT_SCALE = pick_font()
plt.rcParams['font.family'] = [FONT] if FONT == 'DejaVu Sans' else [FONT, 'DejaVu Sans']

# Power BI shows Python visuals at 72 DPI, so the figure is made larger there
# to keep 1920 x 1080 pixels; all text and line sizes follow the same factor Z.
DPI = 72 if IN_POWERBI else 100
FIG_W_IN = 26.667 if IN_POWERBI else 19.2
FIG_H_IN = FIG_W_IN * 9.0 / 16.0
Z = FIG_W_IN / 19.2


def F(pt):
    return pt * Z * FONT_SCALE


def L(v):
    return v * Z


# ---------------------------------------------------------------- drawing helpers
def new_figure():
    fig = plt.figure(figsize=(FIG_W_IN, FIG_H_IN), dpi=DPI)
    fig.patch.set_facecolor(BG)
    bg = fig.add_axes([0, 0, 1, 1])
    bg.set_xlim(0, W)
    bg.set_ylim(H, 0)
    bg.axis('off')
    return fig, bg


def ax_px(fig, x, y, w, h):
    return fig.add_axes([x / W, 1 - (y + h) / H, w / W, h / H])


def card(bg, x, y, w, h):
    bg.add_patch(FancyBboxPatch((x, y), w, h, boxstyle='round,pad=0,rounding_size=8',
                                fc='white', ec=BORDER, lw=L(1.2)))


def style(ax, grid=None):
    for s in ('top', 'right', 'left'):
        ax.spines[s].set_visible(False)
    ax.spines['bottom'].set_color(BORDER)
    ax.tick_params(axis='both', length=0, labelsize=F(12.5), colors=GRAY)
    ax.set_facecolor('none')
    if grid:
        ax.grid(axis=grid, color=GRID, lw=L(1))
        ax.set_axisbelow(True)


def count_ticks():
    return MaxNLocator(nbins=5, integer=True, steps=[1, 2, 5, 10])


def money(v):
    return '${:,.1f}K'.format(v / 1000.0)


def whole(v):
    return '-' if pd.isna(v) else str(int(v))


def short(name):
    for a, b in ((' Memorial Park', '\nMemorial Park'), (' Gardens', '\nGardens'),
                 (' Cemetery', '\nCemetery'), (' Rest', '\nRest')):
        name = name.replace(a, b)
    return name


PX = [30, 656, 1282]          # panel x positions
PY = [268, 664]               # panel y positions
PW, PH = 608, 378             # panel size


def panel(bg, col, row, title, note=None):
    x, y = PX[col], PY[row]
    card(bg, x, y, PW, PH)
    bg.text(x + 22, y + 30, title, color=DARK, fontsize=F(17), fontweight='bold', va='center')
    if note:
        bg.text(x + PW - 22, y + 30, note, color=GRAY, fontsize=F(12), va='center', ha='right')
    return x, y


def header(bg, subtitle):
    bg.add_patch(Rectangle((0, 0), W, 96, color=DARK))
    bg.add_patch(Rectangle((0, 96), W, 4, color=GOLD))
    bg.text(40, 38, 'Graveyard Management Dashboard', color='white', fontsize=F(30), fontweight='bold', va='center')
    if subtitle:
        bg.text(42, 74, subtitle, color=MIST, fontsize=F(14), va='center')


def show_message(title, lines):
    fig, bg = new_figure()
    header(bg, None)
    card(bg, 30, 150, 1860, 420)
    bg.text(70, 230, title, color=DARK, fontsize=F(30), fontweight='bold', va='center')
    for i, t in enumerate(lines):
        bg.text(70, 310 + i * 46, t, color=GRAY, fontsize=F(18), va='center')
    return fig


# ---------------------------------------------------------------- the dashboard
def draw_dashboard(df):
    fig, bg = new_figure()
    n = len(df)
    rev, paid = float(df['BurialFee'].sum()), float(df['AmountPaid'].sum())
    out = rev - paid
    rate = paid / rev if rev > 0 else 0.0
    d0, d1 = df['BurialDate'].min(), df['BurialDate'].max()
    ng = df['Graveyard'].nunique()
    span = '%s \u2013 %s' % (d0.strftime('%b %Y'), d1.strftime('%b %Y'))

    # ---- header (the two drawn "slicers" only appear in the standalone PNG)
    header(bg, 'Burial records  \u00b7  %s  \u00b7  %d graveyard%s  \u00b7  %d records'
           % (span, ng, '' if ng == 1 else 's', n))
    if not IN_POWERBI:
        for x0, w0, label in ((1380, 240, 'Year:  All'), (1636, 254, 'Graveyard:  All')):
            bg.add_patch(FancyBboxPatch((x0, 26), w0, 44, boxstyle='round,pad=0,rounding_size=6',
                                        fc='#3D5058', ec='#6B8590', lw=L(1.2)))
            bg.text(x0 + 18, 48, label, color='white', fontsize=F(14.5), va='center')
            bg.add_patch(Polygon([(x0 + w0 - 32, 44), (x0 + w0 - 20, 44), (x0 + w0 - 26, 52)],
                                 closed=True, fc='white', ec='none'))

    # ---- KPI cards
    kpis = [
        ('TOTAL BURIALS', '%d' % n, span, GREEN),
        ('TOTAL REVENUE', money(rev), 'Burial fees billed (USD)', GOLD),
        ('COLLECTION RATE', '%.1f%%' % (rate * 100), '%s outstanding' % money(out), TEAL),
        ('AVG AGE AT DEATH', '%.1f yrs' % df['AgeAtDeath'].mean(), 'Median %.1f yrs' % df['AgeAtDeath'].median(), SAGE),
        ('AVG DAYS TO BURIAL', '%.1f days' % df['DaysToBurial'].mean(),
         'Range %s\u2013%s days' % (whole(df['DaysToBurial'].min()), whole(df['DaysToBurial'].max())), GREEN),
    ]
    kw, kg, ky, kh = 357.6, 18, 120, 128
    for i, (lab, val, sub, col) in enumerate(kpis):
        kx = 30 + i * (kw + kg)
        card(bg, kx, ky, kw, kh)
        bg.add_patch(Rectangle((kx, ky + 14), 6, kh - 28, color=col))
        bg.text(kx + 28, ky + 32, lab, color=GRAY, fontsize=F(13), fontweight='bold', va='center')
        bg.text(kx + 28, ky + 80, val, color=DARK, fontsize=F(38), fontweight='bold', va='center')
        bg.text(kx + 28, ky + 112, sub, color=GRAY, fontsize=F(13), va='center')

    # ---- (a) Burials by year
    yc = df.groupby(df['BurialDate'].dt.year.astype(str)).size().sort_index()
    note = ('%s = Jan\u2013Nov' % PARTIAL_YEAR) if PARTIAL_YEAR in yc.index else None
    x, y = panel(bg, 0, 0, 'Burials by Year', note)
    ax = ax_px(fig, x + 18, y + 56, PW - 36, PH - 74)
    top = float(yc.max())
    bars = ax.bar(list(yc.index), list(yc.values), width=0.62,
                  color=[SAGE if yr == PARTIAL_YEAR else GREEN for yr in yc.index])
    for b, v in zip(bars, yc.values):
        ax.text(b.get_x() + b.get_width() / 2, v + top * 0.02, str(int(v)), ha='center', va='bottom',
                fontsize=F(14), fontweight='bold', color=DARK)
    pad = (max(len(yc), 4) - len(yc)) / 2.0
    ax.set_xlim(-0.5 - pad, len(yc) - 0.5 + pad)
    ax.set_ylim(0, top * 1.2)
    style(ax, 'y')
    ax.yaxis.set_major_locator(count_ticks())

    # ---- (b) Burials per quarter with trend
    qs = pd.period_range(d0.to_period('Q'), d1.to_period('Q'), freq='Q')
    qc = df.groupby(df['BurialDate'].dt.to_period('Q')).size().reindex(qs, fill_value=0)
    partial_q = str(qs[-1]) == PARTIAL_QUARTER
    x, y = panel(bg, 1, 0, 'Burials per Quarter (with trend)', 'Q4 2026 = Oct\u2013Nov only' if partial_q else None)
    ax = ax_px(fig, x + 18, y + 56, PW - 36, PH - 74)
    xs = list(qs.to_timestamp().to_pydatetime())
    yv = qc.values.astype(float)
    ax.plot(xs, yv, color=GREEN, lw=L(2.6), marker='o', ms=L(6), label='Burials per quarter', zorder=3)
    if partial_q:
        ax.plot(xs[-1:], yv[-1:], marker='o', ms=L(6), mfc='white', mec=GREEN, mew=L(2), ls='none', zorder=4)
    if len(qs) >= 2:
        slope, icpt = np.polyfit(np.arange(len(yv)), yv, 1)
        ax.plot(xs, icpt + slope * np.arange(len(yv)), color=GOLD, lw=L(2.6), ls='--', label='Trend', zorder=2)
    if len(qs) <= 8:
        ax.set_xticks(xs)
        ax.set_xticklabels(['Q%d %d' % (p.quarter, p.year) for p in qs])
    else:
        ax.xaxis.set_major_locator(mdates.MonthLocator(bymonth=1))
        ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
    ax.set_ylim(0, max(yv.max(), 1) * 1.32 + 1)
    style(ax, 'y')
    ax.yaxis.set_major_locator(count_ticks())
    ax.legend(loc='upper left', frameon=False, fontsize=F(13), labelcolor=GRAY, ncol=2,
              handlelength=1.8, borderaxespad=0.1)

    # ---- (c) Plot types donut
    x, y = panel(bg, 2, 0, 'Burials by Plot Type')
    pt = df['PlotType'].value_counts()
    cx, cy, r_out, r_in = x + 168, y + 212, 128, 76
    start = 90.0
    for name, v in pt.items():
        sweep = 360.0 * v / n
        bg.add_patch(Wedge((cx, cy), r_out, -start, -(start - sweep), width=r_out - r_in,
                           fc=PLOT_COLORS.get(name, GRAY), ec='white', lw=L(2.5)))
        start -= sweep
    bg.text(cx, cy - 8, '%d' % n, ha='center', va='center', fontsize=F(34), fontweight='bold', color=DARK)
    bg.text(cx, cy + 26, 'burials', ha='center', va='center', fontsize=F(14), color=GRAY)
    ly = y + 216 - (len(pt) - 1) * 33
    for name, v in pt.items():
        bg.add_patch(Rectangle((x + 330, ly - 10), 18, 18, color=PLOT_COLORS.get(name, GRAY)))
        bg.text(x + 358, ly - 6, name, fontsize=F(15), color=DARK, va='center', fontweight='bold')
        bg.text(x + 358, ly + 18, '%d burials  \u00b7  %.1f%%' % (v, 100.0 * v / n), fontsize=F(13), color=GRAY, va='center')
        ly += 66

    # ---- (d) Causes of death
    x, y = panel(bg, 0, 1, 'Burials by Cause of Death')
    ax = ax_px(fig, x + 182, y + 52, PW - 182 - 22, PH - 66)
    cc = df['CauseOfDeath'].value_counts().head(8)
    slots = 8
    ypos = [slots - 1 - i for i in range(len(cc))]
    ax.barh(ypos, cc.values, color=GREEN, height=0.64)
    ax.set_yticks(ypos)
    ax.set_yticklabels(list(cc.index))
    for yy, v in zip(ypos, cc.values):
        ax.text(v + cc.max() * 0.02, yy, '%d  (%.1f%%)' % (v, 100.0 * v / n), va='center', fontsize=F(13), color=DARK)
    ax.set_xlim(0, cc.max() * 1.32)
    ax.set_ylim(-0.6, slots - 0.4)
    style(ax)
    ax.spines['bottom'].set_visible(False)
    ax.set_xticks([])
    ax.tick_params(axis='y', labelsize=F(13.5), colors=DARK)

    # ---- (e) Age group x gender
    x, y = panel(bg, 1, 1, 'Burials by Age Group and Gender')
    ax = ax_px(fig, x + 18, y + 56, PW - 36, PH - 74)
    ages = pd.cut(df['AgeAtDeath'], [-1, 17, 39, 59, 79, 200], labels=AGE_GROUPS).astype(str)
    ct = pd.crosstab(ages, df['Gender']).reindex(index=AGE_GROUPS, columns=['Male', 'Female'], fill_value=0)
    xi = np.arange(len(AGE_GROUPS))
    bw = 0.36
    b1 = ax.bar(xi - bw / 2, ct['Male'].values, bw, color=TEAL, label='Male')
    b2 = ax.bar(xi + bw / 2, ct['Female'].values, bw, color=GOLD, label='Female')
    peak = max(ct.values.max(), 1)
    for bars_ in (b1, b2):
        for b in bars_:
            if b.get_height() > 0:
                ax.text(b.get_x() + b.get_width() / 2, b.get_height() + peak * 0.015, str(int(b.get_height())),
                        ha='center', va='bottom', fontsize=F(13), color=DARK)
    ax.set_xticks(xi)
    ax.set_xticklabels(AGE_GROUPS)
    ax.set_ylim(0, peak * 1.22)
    style(ax, 'y')
    ax.yaxis.set_major_locator(count_ticks())
    ax.legend(loc='upper left', frameon=False, fontsize=F(13), labelcolor=GRAY, ncol=2,
              handlelength=1.2, borderaxespad=0.1)

    # ---- (f) Revenue by graveyard (collected vs outstanding)
    x, y = panel(bg, 2, 1, 'Revenue by Graveyard')
    ax = ax_px(fig, x + 150, y + 52, PW - 150 - 22, PH - 66)
    g = df.groupby('Graveyard').agg(fee=('BurialFee', 'sum'), paid=('AmountPaid', 'sum'))
    g['out'] = g['fee'] - g['paid']
    g = g.sort_values('fee', ascending=False)
    slots = 4
    ypos = [slots - 1 - i for i in range(len(g))]
    ax.barh(ypos, g['paid'].values, color=GREEN, height=0.55, label='Collected')
    ax.barh(ypos, g['out'].values, left=g['paid'].values, color=GOLD, height=0.55, label='Outstanding')
    ax.set_yticks(ypos)
    ax.set_yticklabels([short(s) for s in g.index])
    for yy, fee in zip(ypos, g['fee'].values):
        ax.text(fee + g['fee'].max() * 0.015, yy, money(fee), va='center', fontsize=F(14), fontweight='bold', color=DARK)
    ax.set_xlim(0, g['fee'].max() * 1.22)
    ax.set_ylim(-0.6, slots - 0.4)
    style(ax)
    ax.spines['bottom'].set_visible(False)
    ax.set_xticks([])
    ax.tick_params(axis='y', labelsize=F(13), colors=DARK)
    ax.legend(loc='lower right', frameon=False, fontsize=F(13), labelcolor=GRAY, handlelength=1.2, borderaxespad=0.1)

    # ---- footer
    if IN_POWERBI:
        foot = 'Rendered by a Python visual in Power BI  \u00b7  Data: Graveyard_Burial_Dataset.xlsx (synthetic, AI-generated).'
    else:
        foot = ('Design preview \u2013 not a Power BI screenshot. Rebuild this dashboard in Power BI Desktop and '
                'capture your own screenshot.     Data: Graveyard_Burial_Dataset.xlsx (synthetic, AI-generated).')
    bg.text(30, 1063, foot, fontsize=F(11.5), color=GRAY, va='center')
    return fig


# ---------------------------------------------------------------- main
data = dataset.copy() if IN_POWERBI else pd.read_excel(EXCEL_PATH, sheet_name='Burials')
missing = [c for c in REQUIRED if c not in data.columns]
if missing:
    fig = show_message('Some fields are missing', [
        'Add these fields to the Values well of the Python visual:',
        ', '.join(missing),
        'Tip: tick every column of the table Burials, and use BurialDate as a plain date (not Date Hierarchy).'])
else:
    data['BurialDate'] = pd.to_datetime(data['BurialDate'], errors='coerce')
    for c in ('AgeAtDeath', 'DaysToBurial', 'BurialFee', 'AmountPaid'):
        data[c] = pd.to_numeric(data[c], errors='coerce')
    data = data.dropna(subset=['BurialDate'])
    if len(data) == 0:
        fig = show_message('No burial records for the current selection',
                           ['Clear a slicer or filter to see the dashboard again.'])
    else:
        fig = draw_dashboard(data)

if IN_POWERBI:
    plt.show()
else:
    fig.savefig(PNG_PATH, dpi=DPI, facecolor=BG)
    print('Saved', PNG_PATH)
