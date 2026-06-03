"""
=============================================================
PRAKTIKUM NLP - PENGOLAHAN DATASET MAKANAN DAERAH BALI
=============================================================
Tahapan:
1. Text Preprocessing (case folding, tokenizing, stopword, stemming)
2. Kamus stopword & normalisasi
3. Normalisasi kata
4. Pengelompokan berdasarkan asal daerah (BALI)
5. Output sebelum & sesudah preprocessing
=============================================================
"""

import pandas as pd
import re
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import os

try:
    from Sastrawi.Stemmer.StemmerFactory import StemmerFactory
    USE_STEMMER = True
except ImportError:
    USE_STEMMER = False
    print("[INFO] PySastrawi tidak tersedia, stemming dilewati.")

# ============================================================
# KAMUS STOPWORD (bahan makanan - kata tidak informatif)
# ============================================================
STOPWORD_DICT = {
    # Kata fungsi umum
    "dan", "atau", "untuk", "dengan", "dari", "ke", "di", "yang", "ini",
    "itu", "ada", "tidak", "juga", "sudah", "akan", "saya", "kamu", "kami",
    "kita", "mereka", "bisa", "lalu", "kemudian", "setelah", "sebelum",
    # Satuan & ukuran
    "sdt", "sdm", "gr", "gram", "kg", "ml", "liter", "butir", "biji",
    "buah", "lembar", "helai", "ruas", "batang", "ikat", "potong", "iris",
    "siung", "tangkai", "sendok", "gelas", "mangkuk", "piring", "secukupnya",
    "sesuai", "selera", "sedikit", "banyak", "cukup", "kira", "kira-kira",
    "kurang", "lebih", "kurleb",
    # Kata instruksi
    "masak", "goreng", "rebus", "tumis", "haluskan", "iris", "potong",
    "aduk", "campur", "tambah", "masukkan", "angkat", "sajikan", "cuci",
    "tiriskan", "panaskan", "kocok", "uleni", "sisihkan", "ambil",
    # Singkatan & noise
    "bbrp", "bisa", "boleh", "skip", "ukuran", "jenis", "warna", "merek",
    "abc", "bango", "royco", "royko", "desaku", "sasa", "masako",
}

# ============================================================
# KAMUS NORMALISASI (variasi -> bentuk baku)
# ============================================================
NORMALIZATION_DICT = {
    "cabe": "cabai",
    "cabe merah": "cabai merah",
    "cabe rawit": "cabai rawit",
    "cabe merah keriting": "cabai merah keriting",
    "cabe merah kriting": "cabai merah keriting",
    "cabai merah kriting": "cabai merah keriting",
    "cabe rawit merah": "cabai rawit merah",
    "lombok": "cabai",
    "lombok merah": "cabai merah",
    "lombok rawit": "cabai rawit",
    "bawang merah kecil": "bawang merah",
    "bw merah": "bawang merah",
    "bamer": "bawang merah",
    "bawang bombay": "bawang bombai",
    "bawang bombei": "bawang bombai",
    "bwg merah": "bawang merah",
    "bwg putih": "bawang putih",
    "baput": "bawang putih",
    "bawang putih kecil": "bawang putih",
    "santan kental": "santan",
    "santan encer": "santan",
    "air santan": "santan",
    "kelapa parut": "kelapa",
    "kelapa muda": "kelapa",
    "laos": "lengkuas",
    "laos geprek": "lengkuas",
    "galangal": "lengkuas",
    "lempuyang": "jahe",
    "sereh": "serai",
    "sereh geprek": "serai",
    "tomat merah": "tomat",
    "tomat segar": "tomat",
    "kunyit segar": "kunyit",
    "kunir": "kunyit",
    "kemiri sangrai": "kemiri",
    "terasi bakar": "terasi",
    "trasi": "terasi",
    "belacan": "terasi",
    "minyak goreng": "minyak",
    "minyak kelapa": "minyak",
    "minyak sayur": "minyak",
    "gula pasir": "gula",
    "gula palm": "gula merah",
    "gula aren": "gula merah",
    "gula jawa": "gula merah",
    "gula kelapa": "gula merah",
    "gula palma": "gula merah",
    "kecap manis": "kecap",
    "kecap asin": "kecap",
    "kaldu ayam": "penyedap",
    "kaldu jamur": "penyedap",
    "kaldu bubuk": "penyedap",
    "penyedap rasa": "penyedap",
    "bumbu penyedap": "penyedap",
    "msg": "penyedap",
    "jeruk nipis": "jeruk nipis",
    "perasan jeruk nipis": "jeruk nipis",
    "air jeruk nipis": "jeruk nipis",
    "lemon": "jeruk nipis",
    "salam": "daun salam",
    "kencur bubuk": "kencur",
    "kelingking kencur": "kencur",
    "kelingking kunyit": "kunyit",
    "base genep": "bumbu genep",
    "base bali": "bumbu bali",
    "bumbu bali komplit": "bumbu bali",
}

# ============================================================
# FUNGSI PREPROCESSING
# ============================================================

def case_folding(text):
    if pd.isna(text):
        return ""
    return str(text).lower()

def clean_text(text):
    text = re.sub(r'[^\w\s,]', ' ', text)
    text = re.sub(r'\d+', ' ', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()

def tokenize(text):
    items = [item.strip() for item in text.split(',')]
    tokens = []
    for item in items:
        words = item.split()
        tokens.extend(words)
    return tokens

def tokenize_ingredients(text):
    items = [item.strip() for item in re.split(r'[,|]+', text)]
    items = [re.sub(r'\s+', ' ', i).strip() for i in items if i.strip()]
    return items

def remove_stopwords(tokens):
    return [t for t in tokens if t not in STOPWORD_DICT and len(t) > 1]

def normalize_text(text):
    sorted_keys = sorted(NORMALIZATION_DICT.keys(), key=len, reverse=True)
    for key in sorted_keys:
        text = re.sub(r'\b' + re.escape(key) + r'\b', NORMALIZATION_DICT[key], text)
    return text

def stem_tokens(tokens):
    if not USE_STEMMER:
        return tokens
    factory = StemmerFactory()
    stemmer = factory.create_stemmer()
    return [stemmer.stem(t) for t in tokens]

def preprocess_bahan(text):
    original = text
    text = case_folding(text)
    text = clean_text(text)
    text = normalize_text(text)
    ingredients = tokenize_ingredients(text)
    result = []
    for ing in ingredients:
        words = ing.split()
        filtered = remove_stopwords(words)
        if filtered:
            result.append(' '.join(filtered))

    return {
        'original': original,
        'after_casefolding': case_folding(original),
        'after_clean': clean_text(case_folding(original)),
        'after_normalization': normalize_text(clean_text(case_folding(original))),
        'after_stopword': result,
        'final': list(set(result)),
    }

# ============================================================
# MAIN PROCESSING
# ============================================================

def main():
    # --------------------------------------------------------
    # PATH - sesuaikan dengan lokasi file kamu
    # --------------------------------------------------------
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))
    INPUT_FILE = os.path.join(BASE_DIR, 'indonesian_recipes_all.xlsx')
    OUTPUT_FILE = os.path.join(BASE_DIR, 'hasil_preprocessing_bali.xlsx')

    print("=" * 60)
    print("LOADING DATA...")
    print(f"Input : {INPUT_FILE}")
    print(f"Output: {OUTPUT_FILE}")

    df = pd.read_excel(INPUT_FILE)
    print(f"Total data: {len(df)} resep")
    print(f"Kolom: {df.columns.tolist()}")
    print(f"\nDistribusi daerah:")
    print(df['asal'].value_counts().to_string())

    # Filter Bali
    df_bali = df[df['asal'] == 'bali'].copy().reset_index(drop=True)
    print(f"\nData Bali: {len(df_bali)} resep")

    # --------------------------------------------------------
    # PREPROCESSING
    # --------------------------------------------------------
    print("\nMelakukan preprocessing...")
    results = []
    for idx, row in df_bali.iterrows():
        proc = preprocess_bahan(row['bahan'])
        results.append({
            'no': idx + 1,
            'judul': row['judul'],
            'asal': row['asal'],
            'bahan_original': proc['original'],
            'after_casefolding': proc['after_casefolding'],
            'after_normalisasi': proc['after_normalization'],
            'after_stopword': ', '.join(proc['after_stopword']),
            'bahan_final': ', '.join(proc['final']),
        })
        if idx < 3:
            print(f"\n--- Contoh #{idx+1}: {row['judul']} ---")
            print(f"  ORIGINAL   : {proc['original'][:120]}...")
            print(f"  CASE FOLD  : {proc['after_casefolding'][:120]}...")
            print(f"  NORMALISASI: {proc['after_normalization'][:120]}...")
            print(f"  STOPWORD   : {', '.join(proc['after_stopword'][:8])}...")

    df_result = pd.DataFrame(results)

    # --------------------------------------------------------
    # KAMUS STOPWORD
    # --------------------------------------------------------
    df_stopword = pd.DataFrame(sorted(STOPWORD_DICT), columns=['stopword'])

    # --------------------------------------------------------
    # KAMUS NORMALISASI
    # --------------------------------------------------------
    df_normalisasi = pd.DataFrame(
        [{'variasi': k, 'bentuk_baku': v} for k, v in sorted(NORMALIZATION_DICT.items())]
    )

    # --------------------------------------------------------
    # PENGELOMPOKAN SEMUA DAERAH
    # --------------------------------------------------------
    group_data = []
    for region, group in df.groupby('asal'):
        group_data.append({
            'daerah': region,
            'jumlah_resep': len(group),
            'contoh_makanan': ', '.join(group['judul'].head(5).tolist()),
        })
    df_group = pd.DataFrame(group_data).sort_values('jumlah_resep', ascending=False)

    # --------------------------------------------------------
    # SIMPAN KE EXCEL
    # --------------------------------------------------------
    print("\nMenyimpan ke Excel...")
    save_to_excel(df_result, df_stopword, df_normalisasi, df_group, OUTPUT_FILE)
    print(f"Tersimpan: {OUTPUT_FILE}")

    return df_result, df_stopword, df_normalisasi, df_group


def save_to_excel(df_result, df_stopword, df_normalisasi, df_group, path):
    wb = Workbook()

    header_font = Font(bold=True, color="FFFFFF", size=11)
    header_fill_blue = PatternFill("solid", start_color="1F4E79")
    header_fill_green = PatternFill("solid", start_color="1E6B3C")
    header_fill_orange = PatternFill("solid", start_color="C05000")
    header_fill_purple = PatternFill("solid", start_color="5C2D91")
    alt_fill = PatternFill("solid", start_color="EFF3F6")
    center = Alignment(horizontal='center', vertical='center', wrap_text=True)
    left_wrap = Alignment(horizontal='left', vertical='top', wrap_text=True)

    thin_border = Border(
        left=Side(style='thin'), right=Side(style='thin'),
        top=Side(style='thin'), bottom=Side(style='thin')
    )

    def style_sheet(ws, df, col_widths, fill_color, title):
        ws.title = title
        headers = df.columns.tolist()
        for col_idx, col_name in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_idx, value=col_name.upper().replace('_', ' '))
            cell.font = header_font
            cell.fill = fill_color
            cell.alignment = center
            cell.border = thin_border

        for row_idx, row in enumerate(df.itertuples(index=False), 2):
            for col_idx, val in enumerate(row, 1):
                cell = ws.cell(row=row_idx, column=col_idx, value=val)
                cell.alignment = left_wrap
                cell.border = thin_border
                if row_idx % 2 == 0:
                    cell.fill = alt_fill

        for col_idx, width in enumerate(col_widths, 1):
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        ws.row_dimensions[1].height = 30
        ws.freeze_panes = 'A2'

    ws1 = wb.active
    style_sheet(ws1, df_result,
                [5, 30, 12, 60, 50, 60, 50, 50],
                header_fill_blue, "Hasil Preprocessing")

    ws2 = wb.create_sheet("Kamus Stopword")
    style_sheet(ws2, df_stopword, [30], header_fill_green, "Kamus Stopword")

    ws3 = wb.create_sheet("Kamus Normalisasi")
    style_sheet(ws3, df_normalisasi, [35, 35], header_fill_orange, "Kamus Normalisasi")

    ws4 = wb.create_sheet("Pengelompokan Daerah")
    style_sheet(ws4, df_group, [25, 15, 70], header_fill_purple, "Pengelompokan Daerah")

    wb.save(path)


if __name__ == '__main__':
    df_result, df_stopword, df_normalisasi, df_group = main()
    print("\nDone! Cek file output.")