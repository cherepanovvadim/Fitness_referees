import os
import pandas as pd
import re
import glob
from datetime import timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side

# === ПУТИ ===
ref_path = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/Список судей.xlsx'
csv_folder = '/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/polar_data_2La_export/coach_export_2025-11-04_08-23-10'

# === НОРМАЛИЗАЦИЯ ===
def normalize(name):
    return re.sub(r'\s+', ' ', str(name).strip().replace('\xa0', '').replace('\u202f', '').replace('\u200b', ''))

def normalize_for_match(name):
    return re.sub(r'[\s_]+', ' ', str(name).strip().lower())

# === ЧТЕНИЕ СПРАВОЧНИКА ===
df_ref = pd.read_excel(ref_path, sheet_name='2Ла')
df_ref = df_ref[df_ref['Имя'].notna()]
df_ref['Имя'] = df_ref['Имя'].astype(str).apply(normalize)
df_ref['Имя Polar'] = df_ref['Имя Polar'].astype(str).apply(normalize)
df_ref['League'] = '2Ла'

# === ЧТЕНИЕ CSV-ФАЙЛОВ ДЛЯ ОПРЕДЕЛЕНИЯ НЕДЕЛИ ===
all_dates = []
csv_files = glob.glob(os.path.join(csv_folder, '*.csv'))

for file_path in csv_files:
    try:
        df = pd.read_csv(file_path, encoding='utf-8')
        if 'День' in df.columns:
            df['День'] = pd.to_datetime(df['День'], dayfirst=True, errors='coerce')
            all_dates += df['День'].dropna().tolist()
    except:
        continue

if not all_dates:
    raise ValueError("❌ Нет данных с датами в CSV-файлах.")

min_date = min(all_dates)
week_number = min_date.isocalendar().week
week_start = min_date - timedelta(days=min_date.weekday())
week_end = week_start + timedelta(days=6)
year = week_start.year

# === ПОДГОТОВКА ВЫХОДНОЙ ТАБЛИЦЫ ===
output_rows = []
for _, row in df_ref.iterrows():
    output_rows.append({
        'Referee Name': row['Имя'],
        'Gender': row.get('Пол', ''),
        'Referee Type': row.get('Роль', ''),
        'League': '2Ла',
        'Week Number': week_number,
        '1st Day of Week': week_start.strftime('%Y-%m-%d'),
        'Last Day of Week': week_end.strftime('%Y-%m-%d'),
        'Year': year,
        'Total Duration': '00:00:00',
        'Training Days': 0,
        'Total Cardioload': 0,
        'Comments': '--'
    })

# === ОБРАБОТКА КАЖДОГО CSV ===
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
        polar_name_clean = normalize_for_match(polar_name_raw)

        for i, ref_row in df_ref.iterrows():
            ref_name_clean = normalize_for_match(ref_row.get('Имя Polar', ''))
            if ref_name_clean == polar_name_clean:
                durations = pd.to_timedelta(df_week['Продолжительность'], errors='coerce')
                total_duration = durations.sum()
                total_duration_str = "00:00:00"
                if pd.notna(total_duration):
                    seconds = int(total_duration.total_seconds())
                    total_duration_str = f"{seconds // 3600:02}:{(seconds % 3600) // 60:02}:{seconds % 60:02}"
                unique_days = df_week['День'].dt.date.nunique()
                cardioload_sum = pd.to_numeric(df_week['Кардионагрузка'], errors='coerce').sum(min_count=1)

                for data_row in output_rows:
                    if normalize_for_match(data_row['Referee Name']) == normalize_for_match(ref_row['Имя']):
                        data_row['Total Duration'] = total_duration_str
                        data_row['Training Days'] = unique_days
                        data_row['Total Cardioload'] = int(cardioload_sum) if pd.notna(cardioload_sum) else 0
                        break
                break
    except:
        continue

# === ФОРМИРОВАНИЕ ИТОГОВОЙ ТАБЛИЦЫ ===
df_final = pd.DataFrame(output_rows)

# Сортировка: сначала главные, потом ассистенты
df_final['Referee Type'] = df_final['Referee Type'].fillna('')
role_order = ['Главный', 'Ассистент']
df_final['RoleOrder'] = df_final['Referee Type'].apply(lambda x: role_order.index(x) if x in role_order else 99)
df_final = df_final.sort_values(by='RoleOrder').drop(columns='RoleOrder')

# Нумерация
df_final['№'] = 0
for role in df_final['Referee Type'].unique():
    mask = df_final['Referee Type'] == role
    df_final.loc[mask, '№'] = range(1, mask.sum() + 1)

# Перестановка колонок
cols = ['№'] + [col for col in df_final.columns if col != '№']
df_final = df_final[cols]

# === СОХРАНЕНИЕ В EXCEL ===
output_file = f"/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/referee_week_report_{year}_week{week_number}_2La.xlsx"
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

green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
yellow = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
red = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")

# Границы
for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
    for cell in row:
        cell.border = thin_border

# Цвета
duration_col = list(df_final.columns).index('Total Duration') + 1
days_col = list(df_final.columns).index('Training Days') + 1
cardio_col = list(df_final.columns).index('Total Cardioload') + 1

for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
    # Duration
    try:
        h, m, s = map(int, str(row[duration_col - 1].value).split(":"))
        sec = h * 3600 + m * 60 + s
        if sec >= 5 * 3600:
            row[duration_col - 1].fill = green
        elif 4 * 3600 <= sec < 5 * 3600:
            row[duration_col - 1].fill = yellow
        else:
            row[duration_col - 1].fill = red
    except:
        pass

    # Days
    td = row[days_col - 1].value
    if isinstance(td, (int, float)):
        if td >= 5:
            row[days_col - 1].fill = green
        elif td == 4:
            row[days_col - 1].fill = yellow
        else:
            row[days_col - 1].fill = red

    # Cardio
    try:
        cl = float(row[cardio_col - 1].value)
        row[cardio_col - 1].fill = green if cl > 300 else red
    except:
        row[cardio_col - 1].fill = red

wb.save(output_file)
print(f"\n✅ Отчёт сохранён: {output_file}")
