# -*- coding: utf-8 -*-
import os
import re
import glob
import pandas as pd
from datetime import datetime, timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side

# === ПУТИ ===
ref_path = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/Список судей.xlsx'
polar_folder = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/polar_data_rpl_1l_export/coach_export_2026-02-18_12-03-35'
garmin_root = '/Users/cherepanovvadim/Downloads'
output_dir = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar'

ref_sheets = {
    'РПЛ': 'RPL',
    '1Л': '1L',
}

# === ВСПОМОГАТЕЛЬНЫЕ ===
def normalize(s):
    return re.sub(r'\s+', ' ', str(s).strip().replace(
        '\xa0', '').replace('\u202f', '').replace('\u200b', ''))

def extract_intervals_id(val) -> str | None:
    if pd.isna(val):
        return None
    m = re.search(r'(\d{5,})', str(val))
    return m.group(1) if m else None

def find_intervals_csv(root: str, intervals_id: str) -> str | None:
    pattern = os.path.join(root, f"i{intervals_id}_activities*.csv")
    candidates = glob.glob(pattern)
    if not candidates:
        return None
    candidates.sort(key=lambda p: os.path.getmtime(p), reverse=True)
    return candidates[0]

def read_intervals_csv(path: str) -> pd.DataFrame | None:
    try:
        df = pd.read_csv(path, sep=None, engine='python')
    except Exception:
        return None
    if 'start_date_local' not in df.columns:
        return None
    df['start_date_local'] = pd.to_datetime(df['start_date_local'], errors='coerce')
    df = df[df['start_date_local'].notna()].copy()
    df['date_only'] = df['start_date_local'].dt.normalize()
    return df

def format_hms(total_seconds: float) -> str:
    if pd.isna(total_seconds):
        total_seconds = 0
    total_seconds = int(total_seconds)
    h = total_seconds // 3600
    m = (total_seconds % 3600) // 60
    s = total_seconds % 60
    return f"{h:02d}:{m:02d}:{s:02d}"

def safe_sum(series) -> float:
    if series is None:
        return 0
    return pd.to_numeric(series, errors='coerce').sum(min_count=1) or 0

def calc_density_score(days, duration_str, cardioload):
    try:
        h, m, s = map(int, str(duration_str).split(":"))
        duration_hours = h + m/60 + s/3600
    except:
        return 0
    if days == 0 or duration_hours == 0 or cardioload == 0:
        return 0

    norm_days, norm_hours, norm_cardio = 6, 7.5, 300
    score = (days/norm_days) * (duration_hours/norm_hours) * (cardioload/norm_cardio) * 100

    # ⚡ анти-читерский фильтр
    cardio_per_hour = cardioload / duration_hours if duration_hours > 0 else 0
    if cardio_per_hour < 25:
        return -1   # спец. код: “читер”
    return round(score, 1)

def colorize_sheet(ws):
    thin_border = Border(
        left=Side(style='thin', color='000000'),
        right=Side(style='thin', color='000000'),
        top=Side(style='thin', color='000000'),
        bottom=Side(style='thin', color='000000')
    )
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = thin_border

    header = [cell.value for cell in ws[1]]

    # — безопасно находим колонки (без чувствительности к пробелам/регистру)
    def find_col(name):
        nm = name.strip().lower()
        for i, h in enumerate(header, start=1):
            if str(h).strip().lower() == nm:
                return i
        raise KeyError(f"Колонка '{name}' не найдена. Заголовки: {header}")

    duration_col = find_col('Total Duration')
    days_col     = find_col('Training Days')
    cardio_col   = find_col('Total Cardioload')
    density_col  = find_col('Density Score')

    green  = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
    yellow = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
    red    = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")
    orange = PatternFill(start_color="F9CB9C", end_color="F9CB9C", fill_type="solid")

    def _to_float(v):
        """Корректно парсим число из Excel (учёт запятой и формата)."""
        if v is None:
            return None
        if isinstance(v, (int, float)):
            return float(v)
        s = str(v).strip().replace(',', '.')
        try:
            return float(s)
        except:
            return None

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        # Duration
        try:
            h, m, s = map(int, str(row[duration_col - 1].value).split(":"))
            total_sec = h * 3600 + m * 60 + s
            if total_sec >= 6 * 3600:
                row[duration_col - 1].fill = green
            elif 4 * 3600 <= total_sec < 6 * 3600:
                row[duration_col - 1].fill = yellow
            else:
                row[duration_col - 1].fill = red
        except:
            pass

        # Training Days
        td = _to_float(row[days_col - 1].value)
        if td is not None:
            if td >= 5:
                row[days_col - 1].fill = green
            elif td == 4:
                row[days_col - 1].fill = yellow
            else:
                row[days_col - 1].fill = red

        # Cardioload
        cl = _to_float(row[cardio_col - 1].value)
        if cl is not None:
            if cl >= 300:
                row[cardio_col - 1].fill = green
            elif cl >= 150:
                row[cardio_col - 1].fill = yellow
            else:
                row[cardio_col - 1].fill = red
        else:
            row[cardio_col - 1].fill = red

        # Density Score (Новая шкала + «читер»)
        ds = _to_float(row[density_col - 1].value)
        if ds is not None:
            if ds < 0:                          # спец-код из calc_density_score → «читер»
                row[density_col - 1].fill = red
            elif 80 <= ds <= 600:               # зелёный: 80–600
                row[density_col - 1].fill = green
            elif ds > 600:                      # оранжевый: >600 (реальная перегрузка)
                row[density_col - 1].fill = orange
            elif 40 <= ds < 80:                 # жёлтый: 40–79.9
                row[density_col - 1].fill = yellow
            else:                                # красный: <40
                row[density_col - 1].fill = red


# === ОСНОВНОЙ КОД ===
def main():
    # === читаем справочник ===
    xls = pd.ExcelFile(ref_path)
    ref_dfs = {}
    for sheet_ru, sheet_code in ref_sheets.items():
        if sheet_ru not in xls.sheet_names:
            continue
        df = pd.read_excel(ref_path, sheet_name=sheet_ru)
        if 'Имя' not in df.columns or 'Имя Polar' not in df.columns:
            continue
        df['Имя'] = df['Имя'].astype(str).apply(normalize)
        df['Имя Polar'] = df['Имя Polar'].astype(str).apply(normalize)
        df['Intervals ID'] = df['Имя Polar'].apply(extract_intervals_id)
        ref_dfs[sheet_code] = df.copy()

    # === определяем неделю по Polar ===
    all_dates = []
    for file_path in glob.glob(os.path.join(polar_folder, '*.csv')):
        try:
            df = pd.read_csv(file_path, encoding='utf-8')
            if 'День' in df.columns:
                df['День'] = pd.to_datetime(df['День'], dayfirst=True, errors='coerce')
                all_dates += df['День'].dropna().tolist()
        except:
            pass
    if not all_dates:
        raise ValueError("❌ Нет валидных дат в Polar CSV.")
    min_date = min(all_dates)
    week_number = min_date.isocalendar().week
    week_start = pd.Timestamp(min_date - timedelta(days=min_date.weekday()))
    week_end = week_start + timedelta(days=6)
    year = week_start.year

    print(f"\n📅 Анализируем неделю {week_number} ({week_start.date()} - {week_end.date()})\n")

    # === создаём Excel ===
    writer_path = os.path.join(output_dir, f'referee_week_report_{year}_week{week_number}_RPL_1L.xlsx')
    with pd.ExcelWriter(writer_path, engine='openpyxl') as writer:
        for league_code, df_ref in ref_dfs.items():
            output_rows = []

            for _, r in df_ref.iterrows():
                row_dict = {
                    '№': 0,
                    'Referee Name': r.get('Имя', ''),
                    'Gender': r.get('Пол', ''),
                    'Referee Type': r.get('Роль', ''),
                    'League': league_code,
                    'Week Number': week_number,
                    '1st Day of Week': week_start.strftime('%Y-%m-%d'),
                    'Last Day of Week': week_end.strftime('%Y-%m-%d'),
                    'Year': year,
                    'Total Duration': '00:00:00',
                    'Training Days': 0,
                    'Total Cardioload': 0,
                    'Density Score': 0,
                    'Comments': '--'
                }

                # === Garmin ===
                intervals_id = r.get('Intervals ID', None)
                if intervals_id:
                    csv_path = find_intervals_csv(garmin_root, intervals_id)
                    if csv_path:
                        print(f"✅ Garmin найден: {r.get('Имя')} (ID {intervals_id}) → {os.path.basename(csv_path)}")
                        df_act = read_intervals_csv(csv_path)
                        if df_act is not None and not df_act.empty:
                            mask = (df_act['date_only'] >= week_start) & (df_act['date_only'] <= week_end)
                            df_week = df_act.loc[mask].copy()
                            if not df_week.empty:
                                total_duration_sec = safe_sum(df_week['elapsed_time'])
                                row_dict['Total Duration'] = format_hms(total_duration_sec)
                                row_dict['Training Days'] = df_week['date_only'].nunique()
                                row_dict['Total Cardioload'] = int(safe_sum(df_week['icu_training_load']))

                # === Polar === (если Garmin пустой)
                if row_dict['Training Days'] == 0:
                    ref_polar_name = normalize(r.get('Имя Polar', ''))
                    for file_path in glob.glob(os.path.join(polar_folder, '*.csv')):
                        filename = os.path.basename(file_path)
                        m = re.match(r'^(.+)_\d{8}_\d{6}\.csv$', filename)
                        if not m:
                            continue
                        csv_name = normalize(m.group(1))
                        if normalize(csv_name).lower() != ref_polar_name.lower():
                            continue
                        try:
                            dfp = pd.read_csv(file_path, encoding='utf-8')
                        except:
                            continue
                        if not {'День', 'Продолжительность', 'Кардионагрузка'}.issubset(dfp.columns):
                            continue
                        dfp['День'] = pd.to_datetime(dfp['День'], dayfirst=True, errors='coerce')
                        dfp = dfp[(dfp['День'] >= week_start) & (dfp['День'] <= week_end)]
                        if dfp.empty:
                            continue
                        durations = pd.to_timedelta(dfp['Продолжительность'], errors='coerce')
                        total_duration = durations.sum()
                        if pd.notna(total_duration):
                            seconds = int(total_duration.total_seconds())
                            row_dict['Total Duration'] = f"{seconds // 3600:02}:{(seconds % 3600)//60:02}:{seconds % 60:02}"
                        row_dict['Training Days'] = dfp['День'].dt.date.nunique()
                        row_dict['Total Cardioload'] = int(pd.to_numeric(dfp['Кардионагрузка'], errors='coerce').sum(min_count=1))
                        print(f"  Polar данные → {row_dict['Total Duration']}, days={row_dict['Training Days']}, cardio={row_dict['Total Cardioload']}")
                        break

                # === Density Score ===
                row_dict['Density Score'] = calc_density_score(
                    row_dict['Training Days'], row_dict['Total Duration'], row_dict['Total Cardioload']
                )
                print(f"  Итог Score={row_dict['Density Score']}\n")
                output_rows.append(row_dict)

            df_final = pd.DataFrame(output_rows)

            # сортировка
            for role in ['Главный', 'Ассистент']:
                mask = df_final['Referee Type'].str.lower() == role.lower()
                df_final.loc[mask, '№'] = range(1, mask.sum() + 1)
            role_order = {'Главный': 0, 'Ассистент': 1}
            df_final['role_sort'] = df_final['Referee Type'].map(role_order).fillna(2)
            df_final.sort_values(by=['role_sort', '№'], inplace=True)
            df_final.drop(columns='role_sort', inplace=True)

            df_final.to_excel(writer, index=False, sheet_name=league_code)

    # раскраска
    wb = load_workbook(writer_path)
    for sheet in wb.sheetnames:
        ws = wb[sheet]
        if ws.max_row < 2:
            continue
        colorize_sheet(ws)
    wb.save(writer_path)
    print(f"\n✅ Итоговый файл создан: {writer_path}")

if __name__ == '__main__':
    main()
