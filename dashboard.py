import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import matplotlib.patches as mpatches
import seaborn as sns
import os

REPORT_XLSX = 'reports/marketing_report.xlsx'
REPORTS_DIR = 'reports'

# ── Шрифт и палитра ─────────────────────────────────────────────
plt.rcParams.update({
    'font.family':      'DejaVu Sans',
    'axes.spines.top':  False,
    'axes.spines.right':False,
    'axes.grid':        True,
    'grid.color':       '#E5E5E5',
    'grid.linewidth':   0.8,
    'axes.facecolor':   '#FAFAFA',
    'figure.facecolor': '#FFFFFF',
})

BLUE   = '#2E75B6'
GRAY   = '#A0A0A0'
GREEN  = '#4CAF50'
RED    = '#E53935'
ORANGE = '#FF9800'
DARK   = '#1F3864'


def load_data():
    perf   = pd.read_excel(REPORT_XLSX, sheet_name='1. Эффективность каналов',  header=2)
    funnel = pd.read_excel(REPORT_XLSX, sheet_name='2. Воронка оплат',           header=2)
    ts     = pd.read_excel(REPORT_XLSX, sheet_name='3. Динамика по неделям',     header=2)

    # Первая колонка — пустой отступ (колонка A), убираем
    perf   = perf.dropna(axis=1, how='all').dropna(subset=['Канал'])
    funnel = funnel.dropna(axis=1, how='all').dropna(subset=['Канал'])
    ts     = ts.dropna(axis=1, how='all').dropna(subset=['Неделя'])

    perf.columns   = perf.columns.str.strip()
    funnel.columns = funnel.columns.str.strip()
    ts.columns     = ts.columns.str.strip()

    perf   = perf[perf['Канал'] != 'Unknown'].reset_index(drop=True)
    perf   = perf.sort_values('ROAS', ascending=False).reset_index(drop=True)

    return perf, funnel, ts


def fmt_rub(x, _):
    """Форматирует ось Y в тысячах рублей."""
    return f'{x/1000:,.0f}К ₽'


def save(fig, name):
    path = os.path.join(REPORTS_DIR, name)
    fig.savefig(path, dpi=150, bbox_inches='tight')
    plt.close(fig)
    print(f'  Сохранён: {path}')


# ── ГРАФИК 1: Расходы vs Выручка (сгруппированные бары) ─────────
def chart_performance(perf):
    channels = perf['Канал']
    x = range(len(channels))
    bar_w = 0.35

    fig, ax = plt.subplots(figsize=(11, 6))
    fig.suptitle('Расходы vs Выручка по каналам', fontsize=15, fontweight='bold',
                 color=DARK, y=1.01)
    ax.set_title('Только оплаченные заказы · сортировка по ROAS (убыв.)',
                 fontsize=10, color='#555555', pad=8)

    bars_spend   = ax.bar([i - bar_w/2 for i in x], perf['Расходы'],
                          width=bar_w, color=GRAY,  label='Расходы',  zorder=3)
    bars_revenue = ax.bar([i + bar_w/2 for i in x], perf['Выручка'],
                          width=bar_w, color=BLUE,  label='Выручка',  zorder=3)

    # Подписи значений над барами
    for bar in bars_spend:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + 1500,
                f'{h/1000:.0f}К', ha='center', va='bottom', fontsize=8, color='#555555')

    for bar in bars_revenue:
        h = bar.get_height()
        ax.text(bar.get_x() + bar.get_width()/2, h + 1500,
                f'{h/1000:.0f}К', ha='center', va='bottom', fontsize=8, color=BLUE, fontweight='bold')

    ax.set_xticks(list(x))
    ax.set_xticklabels(channels, fontsize=11)
    ax.yaxis.set_major_formatter(mticker.FuncFormatter(fmt_rub))
    ax.set_ylabel('Сумма, ₽', fontsize=11)
    ax.legend(fontsize=11, framealpha=0.9)
    ax.set_axisbelow(True)

    save(fig, 'chart_1_performance.png')


# ── ГРАФИК 2: ROAS по каналам с зонами окупаемости ──────────────
def chart_roas(perf):
    fig, ax = plt.subplots(figsize=(10, 6))
    fig.suptitle('Рейтинг окупаемости каналов (ROAS)', fontsize=15,
                 fontweight='bold', color=DARK, y=1.01)
    ax.set_title('ROAS = Выручка / Расходы · линия 1.0 — точка безубыточности',
                 fontsize=10, color='#555555', pad=8)

    colors = [GREEN if r >= 1.0 else RED for r in perf['ROAS']]
    bars = ax.barh(perf['Канал'], perf['ROAS'], color=colors, zorder=3, height=0.55)

    # Линия безубыточности
    ax.axvline(1.0, color=RED, linestyle='--', linewidth=1.5, zorder=4, label='ROAS = 1.0 (ноль)')

    # Подписи справа от бара
    for bar, val in zip(bars, perf['ROAS']):
        ax.text(val + 0.04, bar.get_y() + bar.get_height()/2,
                f'{val:.2f}', va='center', fontsize=11, fontweight='bold',
                color=GREEN if val >= 1.0 else RED)

    ax.set_xlabel('ROAS', fontsize=11)
    ax.invert_yaxis()
    ax.set_axisbelow(True)

    legend_patches = [
        mpatches.Patch(color=GREEN, label='Прибыльный (ROAS ≥ 1)'),
        mpatches.Patch(color=RED,   label='Убыточный (ROAS < 1)'),
    ]
    ax.legend(handles=legend_patches, fontsize=10, framealpha=0.9)

    save(fig, 'chart_2_roas.png')


# ── ГРАФИК 3: Динамика расходов и выручки по неделям ────────────
def chart_timeseries(ts):
    fig, ax1 = plt.subplots(figsize=(12, 6))
    fig.suptitle('Динамика расходов и выручки по неделям', fontsize=15,
                 fontweight='bold', color=DARK, y=1.01)
    ax1.set_title('Правая ось — ROI недели, %', fontsize=10, color='#555555', pad=8)

    weeks = ts['Неделя'].astype(str)
    x = range(len(weeks))

    # Линии расходов и выручки
    ax1.plot(list(x), ts['Расходы'], marker='s', color=GRAY,  linewidth=2,
             label='Расходы', zorder=3)
    ax1.plot(list(x), ts['Выручка'], marker='o', color=BLUE, linewidth=2.5,
             label='Выручка', zorder=3)
    ax1.fill_between(list(x), ts['Выручка'], ts['Расходы'],
                     where=ts['Выручка'] < ts['Расходы'],
                     alpha=0.12, color=RED, label='Зона убытка')

    ax1.set_xticks(list(x))
    ax1.set_xticklabels(weeks, rotation=40, ha='right', fontsize=10)
    ax1.yaxis.set_major_formatter(mticker.FuncFormatter(fmt_rub))
    ax1.set_ylabel('Сумма, ₽', fontsize=11)
    ax1.set_axisbelow(True)

    # Правая ось — ROI
    ax2 = ax1.twinx()
    roi_color = [GREEN if r > 0 else RED for r in ts['ROI, %']]
    ax2.bar(list(x), ts['ROI, %'], color=roi_color, alpha=0.25, width=0.6, zorder=2)
    ax2.axhline(0, color='#AAAAAA', linewidth=0.8, linestyle=':')
    ax2.set_ylabel('ROI, %', fontsize=11, color='#555555')
    ax2.tick_params(axis='y', labelcolor='#555555')

    # Единая легенда
    lines, labels = ax1.get_legend_handles_labels()
    roi_patch = mpatches.Patch(color=GRAY, alpha=0.4, label='ROI, % (бары)')
    ax1.legend(handles=lines + [roi_patch], fontsize=10, loc='upper left', framealpha=0.9)

    save(fig, 'chart_3_weekly_trend.png')


def main():
    os.makedirs(REPORTS_DIR, exist_ok=True)
    perf, funnel, ts = load_data()

    print('Строим графики...')
    chart_performance(perf)
    chart_roas(perf)
    chart_timeseries(ts)
    print('Готово! Все графики в папке reports/')


if __name__ == '__main__':
    main()
