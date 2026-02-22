import os
import pandas as pd
import re
import glob
from datetime import timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side

# === ПУТИ ===
ref_path = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/Список судей.xlsx'
csv_folder = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/polar_data_2Lb_export/coach_export_2025-11-04_08-23-35'

# === НОРМАЛИЗАЦИЯ ===
def normalize(name):
    return re.sub(r'\s+', ' ', str(name).strip().replace('\xa0', '').replace('\u202f', '').replace('\u200b', ''))

def normalize_for_match(name):
    return re.sub(r'[\s_]+', ' ', str(name).strip().lower())

# === ЧТЕНИЕ СПРАВОЧНИКА ===
df_2lb = pd.read_excel(ref_path, sheet_name='2Лб')
df_2lb = df_2lb[df_2lb['Имя'].notna()]
df_2lb['Имя'] = df_2lb['Имя'].astype(str).apply(normalize)
df_2lb['Имя Polar'] = df_2lb['Имя Polar'].astype(str).apply(normalize)
df_2lb['League'] = '2Лб'

# === ЧТЕНИЕ CSV-ФАЙЛОВ ДЛЯ ДАТ ===
all_dates = []
csv_files = glob.glob(os.path.join(csv_folder, '*.csv'))

for file_path in csv_files:
    try:
        df = pd.read_csv(file_path, encoding='utf-8')
        if 'День' in df.columns:
            df['День'] = pd.to_datetime(df['День'], dayfirst=True, errors='coerce')
            all_dates += df['День'].dropna().tolist()
    except Exception as e:
        print(f"⚠️ Ошибка чтения {os.path.basename(file_path)}: {e}")
        continue

if not all_dates:
    raise ValueError("❌ Нет данных с датами в CSV-файлах.")

min_date = min(all_dates)
week_number = min_date.isocalendar().week
week_start = min_date - timedelta(days=min_date.weekday())
week_end = week_start + timedelta(days=6)
year = week_start.year

# === ИНИЦИАЛИЗАЦИЯ ВЫХОДА ===
output_rows = []
for _, row in df_2lb.iterrows():
    output_rows.append({
        'Referee Name': row['Имя'],
        'Gender': row.get('Пол', ''),
        'Referee Type': row.get('Роль', ''),
        'League': '2Лб',
        'Week Number': week_number,
        '1st Day of Week': week_start.strftime('%Y-%m-%d'),
        'Last Day of Week': week_end.strftime('%Y-%m-%d'),
        'Year': year,
        'Total Duration': '00:00:00',
        'Training Days': 0,
        'Total Cardioload': 0,
        'Comments': '--'
    })

# === ОБРАБОТКА CSV ===
for file_path in csv_files:
    filename = os.path.basename(file_path)
    try:
        df = pd.read_csv(file_path, encoding='utf-8')
        if not {'День', 'Продолжительность', 'Кардионагрузка'}.issubset(df.columns):
            continue

        df = df[df['День'].notna()]
        df['День'] = pd.to_datetime(df['День'], dayfirst=True, errors='coerce')
        df = df[df['День'].notna()]
        df_week = df[(df['День'] >= pd.Timestamp(week_start)) & (df['День'] <= pd.Timestamp(week_end))]
        if df_week.empty:
            continue

        match = re.match(r'^(.+)_\d{8}_\d{6}\.csv$', filename)
        if not match:
            continue

        polar_name_raw = match.group(1)
        polar_name_clean = normalize(polar_name_raw)

        # === Сопоставляем строго по "Имя Polar"
        ref_matches = df_2lb[df_2lb['Имя Polar'] == polar_name_clean]
        if ref_matches.empty:
            print(f"⚠️ Не найдено совпадений по Имя Polar: {polar_name_clean}")
            continue
        elif len(ref_matches) > 1:
            print(f"❌ Несколько совпадений по Имя Polar: {polar_name_clean} — уточните в справочнике.")
            continue

        ref_row = ref_matches.iloc[0]

        durations = pd.to_timedelta(df_week['Продолжительность'], errors='coerce')
        total_duration = durations.sum()
        total_duration_str = "00:00:00"
        if pd.notna(total_duration):
            seconds = int(total_duration.total_seconds())
            total_duration_str = f"{seconds // 3600:02}:{(seconds % 3600) // 60:02}:{seconds % 60:02}"
        unique_days = df_week['День'].dt.date.nunique()
        cardioload_sum = pd.to_numeric(df_week['Кардионагрузка'], errors='coerce').sum(min_count=1)

        for data_row in output_rows:
            if normalize(data_row['Referee Name']) == normalize(ref_row['Имя']):
                data_row['Total Duration'] = total_duration_str
                data_row['Training Days'] = unique_days
                data_row['Total Cardioload'] = int(cardioload_sum) if pd.notna(cardioload_sum) else 0
                break

    except Exception as e:
        print(f"⚠️ Ошибка обработки {filename}: {e}")
        continue

# === НУМЕРАЦИЯ ПО РОЛЯМ ===
df_final = pd.DataFrame(output_rows)
df_final['№'] = 0

for role in df_final['Referee Type'].unique():
    role_mask = df_final['Referee Type'] == role
    df_final.loc[role_mask, '№'] = range(1, role_mask.sum() + 1)

# === ПЕРЕСТАВИМ КОЛОНКИ ===
cols = ['№'] + [col for col in df_final.columns if col != '№']
df_final = df_final[cols]

# === СОХРАНЕНИЕ В EXCEL ===
output_file = f"/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/referee_week_report_{year}_week{week_number}_2Lb.xlsx"
df_final.to_excel(output_file, index=False)

# === ЦВЕТОВАЯ РАЗМЕТКА ===
wb = load_workbook(output_file)
ws = wb.active

thin_border = Border(
    left=Side(style='thin', color='000000'),
    right=Side(style='thin', color='000000'),
    top=Side(style='thin', color='000000'),
    bottom=Side(style='thin', color='000000')
)

for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
    for cell in row:
        cell.border = thin_border

duration_col = list(df_final.columns).index('Total Duration') + 1
days_col = list(df_final.columns).index('Training Days') + 1
cardio_col = list(df_final.columns).index('Total Cardioload') + 1

green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
yellow = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
red = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    # Duration
    duration_str = row[duration_col - 1].value
    try:
        h, m, s = map(int, str(duration_str).split(":"))
        total_sec = h * 3600 + m * 60 + s
        if total_sec >= 5 * 3600:
            row[duration_col - 1].fill = green
        elif 4 * 3600 <= total_sec < 5 * 3600:
            row[duration_col - 1].fill = yellow
        else:
            row[duration_col - 1].fill = red
    except:
        pass

    # Training Days
    td = row[days_col - 1].value
    if isinstance(td, (int, float)):
        if td >= 5:
            row[days_col - 1].fill = green
        elif td == 4:
            row[days_col - 1].fill = yellow
        else:
            row[days_col - 1].fill = red

    # Cardio Load
    cl = row[cardio_col - 1].value
    try:
        cl_val = float(cl)
        if cl_val > 300:
            row[cardio_col - 1].fill = green
        else:
            row[cardio_col - 1].fill = red
    except:
        row[cardio_col - 1].fill = red

wb.save(output_file)
print(f"\n✅ Отчёт сохранён с цветами и нумерацией: {output_file}")
