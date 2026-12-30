import os
import glob
import re
import configparser
import warnings
import pandas as pd
from datetime import datetime, date, timedelta

CONFIG_FILE = "config.conf"

BULAN_MAP = {
    "JAN": 1, "FEB": 2, "MAR": 3, "APR": 4, "MEI": 5, "JUN": 6,
    "JUL": 7, "AGU": 8, "SEP": 9, "OKT": 10, "NOV": 11, "DES": 12
}

BULAN_OUTPUT = {
    1: "Jan", 2: "Feb", 3: "Mar", 4: "Apr", 5: "Mei", 6: "Jun",
    7: "Jul", 8: "Agu", 9: "Sep", 10: "Okt", 11: "Nov", 12: "Des"
}

BULAN_NORM_MAP = {
    "jan": "jan", "januari": "jan",
    "feb": "feb", "februari": "feb",
    "mar": "mar", "maret": "mar",
    "apr": "apr", "april": "apr",
    "mei": "mei", "may": "mei",
    "jun": "jun", "juni": "jun",
    "jul": "jul", "juli": "jul",
    "agu": "agu", "ags": "agu", "agustus": "agu", "aug": "agu",
    "sep": "sep", "sept": "sep", "september": "sep",
    "okt": "okt", "oktober": "okt", "oct": "okt",
    "nov": "nov", "november": "nov",
    "des": "des", "desember": "des", "dec": "des"
}

def baca_excel_aman(file_path, **kwargs):
    try:
        return pd.read_excel(file_path, engine="calamine", **kwargs)
    except Exception:
        with warnings.catch_warnings():
            warnings.filterwarnings("ignore")
            return pd.read_excel(file_path, engine="openpyxl", **kwargs)

def parse_custom_date(date_str):
    try:
        parts = str(date_str).strip().split()
        if len(parts) != 3:
            return None
        day = int(parts[0])
        month = BULAN_MAP[parts[1].upper()]
        year = int(parts[2])
        if year < 100:
            year += 2000
        return datetime(year, month, day)
    except Exception:
        return None

def format_ke_tanggal_standar(val_tgl):
    if pd.isnull(val_tgl) or str(val_tgl).strip() == "":
        return ""
    if isinstance(val_tgl, (datetime, date)):
        day = f"{val_tgl.day:02d}"
        month_str = BULAN_OUTPUT[val_tgl.month]
        return f"{day} {month_str} {val_tgl.year}"
    tgl_str = str(val_tgl).strip()
    match_iso = re.match(r'^(\d{4})[-/](\d{1,2})[-/](\d{1,2})', tgl_str)
    if match_iso:
        try:
            year = int(match_iso.group(1))
            month = int(match_iso.group(2))
            day = int(match_iso.group(3))
            dt = datetime(year, month, day)
            return f"{dt.day:02d} {BULAN_OUTPUT[dt.month]} {dt.year}"
        except Exception:
            pass
    return tgl_str

def norm_tgl_rincian(val_tgl):
    if pd.isnull(val_tgl):
        return ""
    if isinstance(val_tgl, (datetime, date)):
        month_str = BULAN_OUTPUT[val_tgl.month].lower()
        return f"{val_tgl.day:02d} {month_str} {val_tgl.year}"
    teks = re.sub(r'\s+', ' ', str(val_tgl).replace('\xa0', ' ').strip()).lower()
    if not teks or teks == "nan" or teks == "none":
        return ""
    match_iso = re.match(r'^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(?:$|\s|t)', teks)
    if match_iso:
        year = int(match_iso.group(1))
        month_num = int(match_iso.group(2))
        day = int(match_iso.group(3))
        if month_num in BULAN_OUTPUT:
            return f"{day:02d} {BULAN_OUTPUT[month_num].lower()} {year}"
    match_dmy = re.match(r'^(\d{1,2})[-/](\d{1,2})[-/](\d{2,4})(?:$|\s)', teks)
    if match_dmy:
        day = int(match_dmy.group(1))
        month_num = int(match_dmy.group(2))
        year = int(match_dmy.group(3))
        if year < 100:
            year += 2000
        if month_num in BULAN_OUTPUT:
            return f"{day:02d} {BULAN_OUTPUT[month_num].lower()} {year}"
    match_txt = re.match(r'^(\d{1,2})\s+([a-z]+)\s+(\d{2,4})$', teks)
    if match_txt:
        day = int(match_txt.group(1))
        month_key = BULAN_NORM_MAP.get(match_txt.group(2), match_txt.group(2))
        year = int(match_txt.group(3))
        if year < 100:
            year += 2000
        return f"{day:02d} {month_key} {year}"
    return teks

def bersihkan_angka(val):
    if pd.isnull(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    teks = str(val).strip()
    if re.match(r'^\d+\.0+$', teks):
        return float(teks)
    val_clean = re.sub(r'[^\d]', '', teks)
    return float(val_clean) if val_clean else 0.0

def bersihkan_faktur(val):
    if pd.isnull(val):
        return ""
    teks = str(val).strip()
    if not teks or teks.lower() == "nan":
        return ""
    return re.sub(r'\.0+$', '', teks).strip()

def ambil_angka_tanggal_dari_teks(teks):
    match = re.search(r'\d{1,2}\s+(?:JAN|FEB|MAR|APR|MEI|JUN|JUL|AGU|SEP|OKT|NOV|DES)\s+\d{2}', teks, re.IGNORECASE)
    if match:
        return match.group(0)
    return None

def proses_file_rincian(file_utama, folder_base, keyword_file):
    print(f"--> Memproses data: {keyword_file}")
    if not os.path.exists(file_utama):
        print(f"--> Lewati, file utama '{file_utama}' tidak ditemukan!")
        return
    if not folder_base or str(folder_base).strip() == "":
        print(f"--> Lewati path folder untuk {keyword_file} di config.conf kosong!")
        return
    if not os.path.exists(folder_base):
        print(f"--> Lewati, folder direktori '{folder_base}' tidak ditemukan di sistem!")
        return

    print(f"--> Membaca file utama: {file_utama}")
    df_utama = baca_excel_aman(file_utama)

    no_faktur_list = []
    tgl_faktur_list = []
    jatuh_tempo_list = []
    nilai_faktur_list = []
    sisa_piutang_list = []
    status_list = []

    used_faktur_per_grup = {}
    ref_cache = {}

    print(f"--> Memulai pemindaian folder bulanan di: {folder_base}")

    for _, row in df_utama.iterrows():
        tgl_input_str = str(row['Tgl Input']).strip() if not pd.isnull(row['Tgl Input']) else ""
        nama_str = str(row.get('Nama', '')).strip().lower() if not pd.isnull(row.get('Nama', '')) else ""
        toko_str = str(row.get('Toko', '')).strip().lower() if not pd.isnull(row.get('Toko', '')) else ""
        tgl_nota_raw = row['Tgl Nota']
        tgl_jth_tempo_raw = row['Tgl Jth Tempo']
        nominal_rincian = bersihkan_angka(row['Nominal Rincian'])

        nota_clean = norm_tgl_rincian(tgl_nota_raw)
        jth_tempo_clean = norm_tgl_rincian(tgl_jth_tempo_raw)
        dt_input = parse_custom_date(tgl_input_str)

        grup_key = (norm_tgl_rincian(tgl_input_str), nama_str, toko_str)
        used_faktur = used_faktur_per_grup.setdefault(grup_key, set())

        found = False
        data_match = {
            "No. Faktur": "", "Tgl Faktur": "", "Jatuh Tempo": "",
            "Nilai Faktur": "", "Sisa Piutang": "", "Status": "SALAH"
        }

        parts_tgl = tgl_input_str.split()

        if dt_input and len(parts_tgl) == 3 and nominal_rincian > 0 and nota_clean and jth_tempo_clean:
            bulan_folder_nama = parts_tgl[1].upper()
            path_folder_bulan = os.path.join(folder_base, bulan_folder_nama)

            if os.path.exists(path_folder_bulan):
                semua_file_di_bulan = glob.glob(os.path.join(path_folder_bulan, "*.xlsx"))
                files_kandidat = []

                tgl_awal_toleransi = dt_input - timedelta(days=5)
                tgl_akhir_toleransi = dt_input + timedelta(days=5)

                for f_path in semua_file_di_bulan:
                    nama_file = os.path.basename(f_path)
                    if keyword_file in nama_file:
                        tgl_file_str = ambil_angka_tanggal_dari_teks(nama_file)
                        if tgl_file_str:
                            dt_file = parse_custom_date(tgl_file_str)
                            if dt_file and (tgl_awal_toleransi <= dt_file <= tgl_akhir_toleransi):
                                selisih_hari = abs((dt_file - dt_input).days)
                                files_kandidat.append((selisih_hari, nama_file, f_path))

                files_kandidat.sort(key=lambda x: (x[0], x[1]))

                for _, _, f_ref in files_kandidat:
                    if f_ref not in ref_cache:
                        try:
                            ref_cache[f_ref] = baca_excel_aman(f_ref, header=None)
                        except Exception:
                            ref_cache[f_ref] = None

                    df_ref = ref_cache[f_ref]
                    if df_ref is None:
                        continue

                    for _, row_ref in df_ref.iterrows():
                        if len(row_ref) < 7:
                            continue

                        faktur_ref = bersihkan_faktur(row_ref[0])
                        if not faktur_ref or faktur_ref in used_faktur:
                            continue

                        ref_nilai = bersihkan_angka(row_ref[5])
                        if abs(ref_nilai - nominal_rincian) >= 0.01:
                            continue

                        tgl_faktur_standar = format_ke_tanggal_standar(row_ref[1])
                        jatuh_tempo_standar = format_ke_tanggal_standar(row_ref[3])

                        if (
                            nota_clean == norm_tgl_rincian(tgl_faktur_standar)
                            and jth_tempo_clean == norm_tgl_rincian(jatuh_tempo_standar)
                        ):
                            data_match["No. Faktur"] = faktur_ref
                            data_match["Tgl Faktur"] = tgl_faktur_standar
                            data_match["Jatuh Tempo"] = jatuh_tempo_standar
                            data_match["Nilai Faktur"] = row_ref[5]
                            data_match["Sisa Piutang"] = row_ref[6]
                            data_match["Status"] = "BENAR"
                            used_faktur.add(faktur_ref)
                            found = True
                            break

                    if found:
                        break

        no_faktur_list.append(data_match["No. Faktur"])
        tgl_faktur_list.append(data_match["Tgl Faktur"])
        jatuh_tempo_list.append(data_match["Jatuh Tempo"])
        nilai_faktur_list.append(data_match["Nilai Faktur"])
        sisa_piutang_list.append(data_match["Sisa Piutang"])
        status_list.append(data_match["Status"])

    df_utama['No. Faktur'] = no_faktur_list
    df_utama['Tgl Faktur'] = tgl_faktur_list
    df_utama['Jatuh Tempo'] = jatuh_tempo_list
    df_utama['Nilai Faktur'] = nilai_faktur_list
    df_utama['Sisa Piutang'] = sisa_piutang_list
    df_utama['Status Validasi'] = status_list

    df_utama.to_excel(file_utama, index=False)
    print(f"--> Berhasil! File '{file_utama}' telah diperbarui.")

def main():
    if not os.path.exists(CONFIG_FILE):
        print(f"--> Error file konfigurasi '{CONFIG_FILE}' tidak ditemukan!")
        return

    config = configparser.ConfigParser()
    config.read(CONFIG_FILE)

    path_irc = ""
    path_zn = ""

    if config.has_section('DIR'):
        path_irc = config.get('DIR', 'irc', fallback='').strip()
        path_zn = config.get('DIR', 'zn', fallback='').strip()
    else:
        print("--> Peringatan, section [DIR] tidak ditemukan di config.conf!")

    proses_file_rincian(
        file_utama="Hasil_Ekstrak_Rincian_IRC_temp.xlsx",
        folder_base=path_irc,
        keyword_file="IRC"
    )

    proses_file_rincian(
        file_utama="Hasil_Ekstrak_Rincian_ZN_temp.xlsx",
        folder_base=path_zn,
        keyword_file="ZN"
    )

    print("--> Semua proses pengolahan selesai.")

if __name__ == "__main__":
    main()
