import os
import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule

# ── Цветовая схема ──────────────────────────────────────────────
COLOR_HEADER_BG   = '1F3864'   # тёмно-синий
COLOR_HEADER_FONT = 'FFFFFF'   # белый
COLOR_ROW_ODD     = 'EBF0FA'   # светло-голубой
COLOR_ROW_EVEN    = 'FFFFFF'   # белый
COLOR_TITLE_BG    = '2E75B6'   # средне-синий
COLOR_POSITIVE    = 'C6EFCE'   # зелёный фон
COLOR_NEGATIVE    = 'FFC7CE'   # красный фон
COLOR_BORDER      = 'BDD7EE'   # голубая рамка

REPORTS_DIR = 'reports'


# ── Парсинг дат ─────────────────────────────────────────────────

def _parse_dates_multiformat(series: pd.Series) -> pd.Series:
    formats = [
        '%Y-%m-%d',
        '%Y/%m/%d',
        '%d.%m.%Y',
        '%d/%m/%Y',
        '%B %d %Y',
        '%B %-d %Y',
    ]
    result = pd.Series(pd.NaT, index=series.index)
    remaining = series.copy()

    for fmt in formats:
        mask = result.isna() & remaining.notna()
        if not mask.any():
            break
        try:
            parsed = pd.to_datetime(remaining[mask], format=fmt, errors='coerce')
            filled = parsed.notna()
            result[mask] = parsed
            remaining[mask & filled] = np.nan
        except ValueError:
            continue

    still_missing = result.isna() & series.notna()
    if still_missing.any():
        result[still_missing] = pd.to_datetime(
            series[still_missing], errors='coerce', infer_datetime_format=True
        )
    return result


def clean_marketing_data(orders_path, spend_path):
    orders = pd.read_csv(orders_path)
    spend = pd.read_csv(spend_path)

    def parse_dates(df, column):
        df[column] = _parse_dates_multiformat(df[column].astype(str).replace('nan', np.nan))
        return df

    orders = parse_dates(orders, 'Дата')
    orders['Статус оплаты'] = orders['Статус оплаты'].str.strip().str.capitalize()
    orders['Канал привлечения'] = orders['Канал привлечения'].str.strip().str.capitalize()
    orders['Сумма'] = orders['Сумма'].fillna(0)
    orders['Канал привлечения'] = orders['Канал привлечения'].fillna('Unknown')
    orders['Статус оплаты'] = orders['Статус оплаты'].fillna('Не указан')

    spend = parse_dates(spend, 'Дата')
    spend['Канал'] = spend['Канал'].str.strip().str.capitalize()
    spend['Канал'] = spend['Канал'].fillna('Unknown')
    spend['Потрачено'] = spend['Потрачено'].fillna(0)

    return orders, spend


# ── Построение таблиц ───────────────────────────────────────────

def build_performance_table(orders, spend):
    channel_spend = spend.groupby('Канал')['Потрачено'].sum().reset_index()
    channel_spend.columns = ['Канал', 'Расходы']

    paid = orders[orders['Статус оплаты'] == 'Оплачен']
    channel_revenue = paid.groupby('Канал привлечения').agg(
        Заказов=('ID', 'count'),
        Выручка=('Сумма', 'sum')
    ).reset_index()
    channel_revenue.columns = ['Канал', 'Заказов', 'Выручка']

    perf = pd.merge(channel_spend, channel_revenue, on='Канал', how='outer').fillna(0)

    perf['CAC'] = np.where(perf['Заказов'] > 0, perf['Расходы'] / perf['Заказов'], 0).round(0)
    perf['AOV'] = np.where(perf['Заказов'] > 0, perf['Выручка'] / perf['Заказов'], 0).round(0)
    perf['ROAS'] = np.where(perf['Расходы'] > 0, perf['Выручка'] / perf['Расходы'], 0).round(2)
    perf['Прибыль'] = perf['Выручка'] - perf['Расходы']

    return perf.sort_values('ROAS', ascending=False).reset_index(drop=True)


def build_funnel_table(orders):
    total = orders.groupby('Канал привлечения')['ID'].count().rename('Всего заказов')
    status_pct = (
        pd.crosstab(orders['Канал привлечения'], orders['Статус оплаты'], normalize='index') * 100
    ).round(1)
    funnel = pd.concat([total, status_pct], axis=1).reset_index()
    funnel.columns.name = None
    return funnel.rename(columns={'Канал привлечения': 'Канал'})


def _floor_to_monday(dates):
    return dates - pd.to_timedelta(dates.dt.dayofweek, unit='D')


def build_timeseries_table(orders, spend):
    paid = orders[orders['Статус оплаты'] == 'Оплачен'].dropna(subset=['Дата']).copy()
    paid['Неделя'] = _floor_to_monday(paid['Дата'])
    revenue_by_week = paid.groupby('Неделя')['Сумма'].sum().rename('Выручка')

    spend_clean = spend.dropna(subset=['Дата']).copy()
    spend_clean['Неделя'] = _floor_to_monday(spend_clean['Дата'])
    spend_by_week = spend_clean.groupby('Неделя')['Потрачено'].sum().rename('Расходы')

    ts = pd.concat([spend_by_week, revenue_by_week], axis=1).fillna(0).sort_index().reset_index()
    ts['ROI, %'] = np.where(
        ts['Расходы'] > 0,
        ((ts['Выручка'] - ts['Расходы']) / ts['Расходы'] * 100).round(1),
        0
    )
    ts['Неделя'] = ts['Неделя'].dt.strftime('%Y-%m-%d')
    return ts


def build_optimization_table(perf):
    total_spend = perf['Расходы'].sum()
    total_revenue = perf['Выручка'].sum()

    opt = perf[['Канал', 'Расходы', 'Прибыль']].copy()

    opt['Доля расходов, %'] = np.where(
        total_spend > 0, (opt['Расходы'] / total_spend * 100).round(1), 0
    )
    opt['Доля выручки, %'] = np.where(
        total_revenue > 0,
        (opt['Прибыль'].clip(lower=0) / total_revenue * 100).round(1),
        0
    )
    opt['ROAS'] = perf['ROAS'].values
    opt['Индекс эффективности'] = np.where(
        opt['Доля расходов, %'] > 0,
        (opt['ROAS'] / opt['ROAS'].replace(0, np.nan).mean()).round(2),
        0
    ).round(2)

    return opt[
        ['Канал', 'Расходы', 'Прибыль', 'Доля расходов, %', 'Доля выручки, %', 'ROAS', 'Индекс эффективности']
    ].sort_values('Индекс эффективности', ascending=False).reset_index(drop=True)


# ── Excel-форматирование ─────────────────────────────────────────

def _make_border(color=COLOR_BORDER):
    side = Side(style='thin', color=color)
    return Border(left=side, right=side, top=side, bottom=side)


def _header_font():
    return Font(name='Calibri', bold=True, color=COLOR_HEADER_FONT, size=11)


def _title_font():
    return Font(name='Calibri', bold=True, color=COLOR_HEADER_FONT, size=13)


def _cell_font():
    return Font(name='Calibri', size=11)


def _write_sheet(ws, df, title, col_formats=None, roas_col=None, roi_col=None):
    """
    Записывает DataFrame на лист с заголовком, форматированием и условной окраской.
    col_formats: dict {col_name: excel_format_str}
    roas_col: название колонки ROAS для цветового выделения
    roi_col: название колонки ROI для цветового выделения
    """
    col_formats = col_formats or {}
    START_ROW = 3   # строка заголовка таблицы (1-я и 2-я — для title)
    START_COL = 2   # колонка B — отступ слева

    # ── Заголовок листа ──
    title_cell = ws.cell(row=1, column=START_COL, value=title)
    title_cell.font = _title_font()
    title_cell.fill = PatternFill('solid', fgColor=COLOR_TITLE_BG)
    title_cell.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 8   # пустая строка-отступ

    cols = list(df.columns)
    n_cols = len(cols)

    # ── Шапка таблицы ──
    for ci, col_name in enumerate(cols, start=START_COL):
        cell = ws.cell(row=START_ROW, column=ci, value=col_name)
        cell.font = _header_font()
        cell.fill = PatternFill('solid', fgColor=COLOR_HEADER_BG)
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell.border = _make_border('FFFFFF')
    ws.row_dimensions[START_ROW].height = 32

    # ── Данные ──
    for ri, row in enumerate(df.itertuples(index=False), start=1):
        excel_row = START_ROW + ri
        bg = COLOR_ROW_ODD if ri % 2 == 1 else COLOR_ROW_EVEN
        ws.row_dimensions[excel_row].height = 20

        for ci, (col_name, value) in enumerate(zip(cols, row), start=START_COL):
            cell = ws.cell(row=excel_row, column=ci, value=value)
            cell.font = _cell_font()
            cell.fill = PatternFill('solid', fgColor=bg)
            cell.border = _make_border()
            cell.alignment = Alignment(
                horizontal='right' if isinstance(value, (int, float)) else 'left',
                vertical='center',
                indent=1
            )
            # Числовой формат колонки
            if col_name in col_formats:
                cell.number_format = col_formats[col_name]

            # Цветовое выделение: ROAS и Индекс
            if col_name in (roas_col, 'Индекс эффективности') and isinstance(value, (int, float)):
                if value >= 1.5:
                    cell.fill = PatternFill('solid', fgColor='C6EFCE')
                elif value >= 1.0:
                    cell.fill = PatternFill('solid', fgColor='FFEB9C')
                else:
                    cell.fill = PatternFill('solid', fgColor='FFC7CE')

            # Цветовое выделение: ROI
            if col_name == roi_col and isinstance(value, (int, float)):
                if value > 0:
                    cell.fill = PatternFill('solid', fgColor='C6EFCE')
                elif value < 0:
                    cell.fill = PatternFill('solid', fgColor='FFC7CE')

            # Цветовое выделение: Прибыль
            if col_name == 'Прибыль' and isinstance(value, (int, float)):
                if value > 0:
                    cell.fill = PatternFill('solid', fgColor='C6EFCE')
                elif value < 0:
                    cell.fill = PatternFill('solid', fgColor='FFC7CE')

    # ── Ширина колонок ──
    for ci, col_name in enumerate(cols, start=START_COL):
        max_len = max(
            len(str(col_name)),
            df[col_name].astype(str).str.len().max()
        )
        ws.column_dimensions[get_column_letter(ci)].width = min(max(max_len + 4, 12), 30)

    # Колонка A — узкий отступ
    ws.column_dimensions['A'].width = 2

    # Заморозить шапку
    ws.freeze_panes = ws.cell(row=START_ROW + 1, column=START_COL)

    # Убрать сетку
    ws.sheet_view.showGridLines = False


def save_excel(perf, funnel, ts, opt, output_path):
    wb = Workbook()
    wb.remove(wb.active)  # удаляем пустой лист

    # ── Лист 1: Эффективность каналов ──
    ws1 = wb.create_sheet('1. Эффективность каналов')
    _write_sheet(
        ws1, perf,
        title='Эффективность каналов — расходы, выручка, юнит-экономика',
        col_formats={
            'Расходы':  '#,##0 ₽',
            'Выручка':  '#,##0 ₽',
            'Прибыль':  '#,##0 ₽',
            'CAC':      '#,##0 ₽',
            'AOV':      '#,##0 ₽',
            'ROAS':     '0.00',
            'Заказов':  '0',
        },
        roas_col='ROAS',
    )

    # ── Лист 2: Воронка оплат ──
    ws2 = wb.create_sheet('2. Воронка оплат')
    _write_sheet(
        ws2, funnel,
        title='Воронка оплат — распределение статусов заказов по каналам, %',
        col_formats={c: '0.0"%"' for c in funnel.columns if c not in ('Канал', 'Всего заказов')},
    )

    # ── Лист 3: Динамика по неделям ──
    ws3 = wb.create_sheet('3. Динамика по неделям')
    _write_sheet(
        ws3, ts,
        title='Динамика по неделям — расходы, выручка и ROI',
        col_formats={
            'Расходы': '#,##0 ₽',
            'Выручка': '#,##0 ₽',
            'ROI, %':  '0.0"%"',
        },
        roi_col='ROI, %',
    )

    # ── Лист 4: Оптимизация бюджета ──
    ws4 = wb.create_sheet('4. Оптимизация бюджета')
    _write_sheet(
        ws4, opt,
        title='Оптимизация бюджета — доли расходов и выручки, индекс эффективности',
        col_formats={
            'Расходы':             '#,##0 ₽',
            'Прибыль':             '#,##0 ₽',
            'Доля расходов, %':    '0.0"%"',
            'Доля выручки, %':     '0.0"%"',
            'ROAS':                '0.00',
            'Индекс эффективности':'0.00',
        },
        roas_col='ROAS',
    )

    wb.save(output_path)


# ── Точка входа ─────────────────────────────────────────────────

def main():
    orders, spend = clean_marketing_data('baza/orders.csv', 'baza/ad_spend.csv')

    perf   = build_performance_table(orders, spend)
    funnel = build_funnel_table(orders)
    ts     = build_timeseries_table(orders, spend)
    opt    = build_optimization_table(perf)

    os.makedirs(REPORTS_DIR, exist_ok=True)
    report_path = os.path.join(REPORTS_DIR, 'marketing_report.xlsx')
    save_excel(perf, funnel, ts, opt, report_path)

    print("=" * 55)
    print("ТАБЛИЦА 1+2: Эффективность каналов")
    print("=" * 55)
    print(perf[['Канал', 'Расходы', 'Выручка', 'CAC', 'AOV', 'ROAS']].to_string(index=False))

    print("\n" + "=" * 55)
    print("ТАБЛИЦА 3: Воронка оплат (%)")
    print("=" * 55)
    print(funnel.to_string(index=False))

    print("\n" + "=" * 55)
    print("ТАБЛИЦА 4: Динамика по неделям")
    print("=" * 55)
    print(ts.to_string(index=False))

    print("\n" + "=" * 55)
    print("ТАБЛИЦА 5: Оптимизация бюджета")
    print("=" * 55)
    print(opt.to_string(index=False))

    print(f"\nОтчёт сохранён: {report_path}")


if __name__ == '__main__':
    main()
