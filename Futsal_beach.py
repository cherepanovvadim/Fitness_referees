# -*- coding: utf-8 -*-
import os
import re
import glob
import pandas as pd
from datetime import timedelta
from openpyxl import load_workbook
from openpyxl.styles import PatternFill, Border, Side

# === ПУТИ / МЕНЯЕШЬ ТОЛЬКО ЭТО ===
export_subfolder = "coach_export_2026-01-14_19-04-58"  # <-- меняй только эту строку
base_csv_dir = "/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/polar_data_futsal_beach_export"
csv_folder = os.path.join(base_csv_dir, export_subfolder)

ref_path = "/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/Список судей.xlsx"
output_file = "/Users/cherepanovvadim/Desktop/РФС/Отчеты Polar/referee_week_report_{year}_week{week}_Futsal_Beach.xlsx"
# =================================

def normalize(name):
    return re.sub(r"\s+", " ", str(name).strip().replace("\xa0","").replace("\u202f","").replace("\u200b",""))

def normalize_for_match(name):
    return re.sub(r"[\s_]+", " ", str(name).strip().lower())

# === СПРАВОЧНИК ===
# Листы в книге должны называться именно так:
# - "Футзал"
# - "Пляжный футбол"
ref_sheets = {"Футзал": "Футзал", "Пляжный футбол": "Пляжный футбол"}
ref_data = {}

for sheet_name in ref_sheets:
    try:
        df = pd.read_excel(ref_path, sheet_name=sheet_name)
    except Exception as e:
        raise ValueError(f"❌ Нет листа '{sheet_name}' в файле справочника: {e}")

    if "Имя" not in df.columns:
        raise ValueError(f"❌ В листе '{sheet_name}' нет обязательной колонки 'Имя'.")

    # Если нет колонки Имя Polar — создадим пустую
    if "Имя Polar" not in df.columns:
        df["Имя Polar"] = ""

    df = df[df["Имя"].notna()].copy()
    df["Имя"] = df["Имя"].astype(str).apply(normalize)
    df["Имя Polar"] = df["Имя Polar"].astype(str).apply(normalize)
    # Роль у всех одна
    df["Роль"] = "Судья"
    df["League"] = sheet_name  # для явной фиксации названия лиги
    ref_data[sheet_name] = df

# === АВТО-ОПРЕДЕЛЕНИЕ НЕДЕЛИ ПО CSV ===
all_dates = []
csv_files = glob.glob(os.path.join(csv_folder, "*.csv"))
if not csv_files:
    raise ValueError(f"❌ В папке нет CSV: {csv_folder}")

for file_path in csv_files:
    try:
        df = pd.read_csv(file_path, encoding="utf-8")
        if "День" in df.columns:
            df["День"] = pd.to_datetime(df["День"], dayfirst=True, errors="coerce")
            all_dates += df["День"].dropna().tolist()
    except Exception as e:
        print(f"⚠️ Ошибка чтения {os.path.basename(file_path)}: {e}")

if not all_dates:
    raise ValueError("❌ Нет валидных дат в CSV. Проверь колонку 'День' и содержимое выгрузки.")

min_date = min(all_dates)
week_number = min_date.isocalendar().week
week_start = min_date - timedelta(days=min_date.weekday())
week_end = week_start + timedelta(days=6)
year = week_start.year

# === ОБРАБОТКА ПО ЛИГАМ (аналогично «хорошему» скрипту) ===
writer_path = output_file.format(year=year, week=week_number)
with pd.ExcelWriter(writer_path, engine="openpyxl") as writer:
    for league_sheet, _alias in ref_sheets.items():
        df_ref = ref_data[league_sheet]

        # Каркас — все из справочника, нули по умолчанию
        output_rows = []
        for _, row in df_ref.iterrows():
            output_rows.append({
                "Referee Name": row["Имя"],
                "Gender": row.get("Пол", ""),
                "Referee Type": "Судья",
                "League": league_sheet,
                "Week Number": week_number,
                "1st Day of Week": week_start.strftime("%Y-%m-%d"),
                "Last Day of Week": week_end.strftime("%Y-%m-%d"),
                "Year": year,
                "Total Duration": "00:00:00",
                "Training Days": 0,
                "Total Cardioload": 0,
                "Comments": "--",
            })

        # Проход по CSV: ищем совпадение по Имя Polar
        for file_path in csv_files:
            filename = os.path.basename(file_path)
            try:
                match = re.match(r"^(.+)_\d{8}_\d{6}\.csv$", filename)
                if not match:
                    continue

                polar_name_raw = match.group(1)
                polar_name_clean = normalize_for_match(polar_name_raw)

                # ищем в справочнике строку с таким Имя Polar
                match_rows = df_ref[df_ref["Имя Polar"].astype(str).apply(normalize_for_match) == polar_name_clean]
                if match_rows.empty:
                    continue  # нет привязки — оставляем нули

                # читаем csv
                df = pd.read_csv(file_path, encoding="utf-8")
                if not {"День","Продолжительность","Кардионагрузка"}.issubset(df.columns):
                    continue

                df = df[df["День"].notna()].copy()
                df["День"] = pd.to_datetime(df["День"], dayfirst=True, errors="coerce")
                df = df[df["День"].notna()]

                # Фильтр на нашу неделю
                df_week = df[(df["День"] >= pd.Timestamp(week_start)) & (df["День"] <= pd.Timestamp(week_end))]
                if df_week.empty:
                    continue

                # Агрегации
                durations = pd.to_timedelta(df_week["Продолжительность"], errors="coerce")
                total_duration = durations.sum()
                if pd.notna(total_duration):
                    seconds = int(total_duration.total_seconds())
                    total_duration_str = f"{seconds // 3600:02}:{(seconds % 3600) // 60:02}:{seconds % 60:02}"
                else:
                    total_duration_str = "00:00:00"

                unique_days = df_week["День"].dt.date.nunique()
                cardioload_sum = pd.to_numeric(df_week["Кардионагрузка"], errors="coerce").sum(min_count=1)
                cardioload_sum = int(cardioload_sum) if pd.notna(cardioload_sum) else 0

                # Обновляем по настоящему имени судьи
                for _, ref_row in match_rows.iterrows():
                    ref_name_norm = normalize_for_match(ref_row["Имя"])
                    for data_row in output_rows:
                        if normalize_for_match(data_row["Referee Name"]) == ref_name_norm:
                            data_row["Total Duration"] = total_duration_str
                            data_row["Training Days"] = unique_days
                            data_row["Total Cardioload"] = cardioload_sum
                            break

            except Exception as e:
                print(f"⚠️ Ошибка обработки {filename}: {e}")
                continue

        # ДФ итоговый: одна роль → сквозная нумерация
        df_final = pd.DataFrame(output_rows)
        df_final = df_final.sort_values(by=["Referee Name"]).reset_index(drop=True)
        df_final.insert(0, "№", range(1, len(df_final) + 1))

        # Сохраняем на лист: ровно этими именами
        df_final.to_excel(writer, index=False, sheet_name=league_sheet)

# === ЦВЕТОВАЯ РАЗМЕТКА + ГРАНИЦЫ ===
wb = load_workbook(writer_path)
green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
yellow = PatternFill(start_color="FFF59D", end_color="FFF59D", fill_type="solid")
red = PatternFill(start_color="F4CCCC", end_color="F4CCCC", fill_type="solid")

thin_border = Border(
    left=Side(style="thin", color="000000"),
    right=Side(style="thin", color="000000"),
    top=Side(style="thin", color="000000"),
    bottom=Side(style="thin", color="000000")
)

for sheet_name in ["Футзал", "Пляжный футбол"]:
    ws = wb[sheet_name]

    # Границы для всех ячеек
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, min_col=1, max_col=ws.max_column):
        for cell in row:
            cell.border = thin_border

    header = [cell.value for cell in ws[1]]
    def col_idx(col):
        return header.index(col) + 1 if col in header else None

    duration_col = col_idx("Total Duration")
    days_col = col_idx("Training Days")
    cardio_col = col_idx("Total Cardioload")

    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        # Total Duration
        if duration_col:
            val = row[duration_col - 1].value
            try:
                h, m, s = map(int, str(val).split(":"))
                total_sec = h * 3600 + m * 60 + s
                if total_sec >= 4 * 3600:
                    row[duration_col - 1].fill = green
                elif 3 * 3600 <= total_sec < 4 * 3600:
                    row[duration_col - 1].fill = yellow
                else:
                    row[duration_col - 1].fill = red
            except:
                pass

        # Training Days
        if days_col:
            try:
                td = int(row[days_col - 1].value)
                if td >= 4:
                    row[days_col - 1].fill = green
                elif td == 3:
                    row[days_col - 1].fill = yellow
                else:
                    row[days_col - 1].fill = red
            except:
                pass

        # Total Cardioload
        if cardio_col:
            try:
                cl = float(row[cardio_col - 1].value)
                row[cardio_col - 1].fill = green if cl > 250 else red
            except:
                row[cardio_col - 1].fill = red

wb.save(writer_path)

print(f"\n✅ Итоговый файл создан: {writer_path}")
print(f"📁 Входная папка с CSV: {csv_folder}")
