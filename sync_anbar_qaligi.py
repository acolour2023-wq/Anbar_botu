import os
import sys
import time
import openpyxl
import psycopg2

if sys.stdout:
    try:
        sys.stdout.reconfigure(encoding='utf-8', errors='replace')
    except Exception:
        pass

DATABASE_URL = os.environ.get(
    "DATABASE_URL",
    "postgresql://neondb_owner:npg_5ImHSDlnZJ6s@ep-blue-feather-as3nt6qo-pooler.c-4.eu-central-1.aws.neon.tech/neondb?sslmode=require"
)

def normalize_header(text):
    if not text:
        return ""
    text = str(text).strip()
    replacements = {
        'İ': 'i', 'I': 'i', 'İ': 'i', 'ı': 'i',
        'Ə': 'e', 'ə': 'e',
        'Ö': 'o', 'ö': 'o',
        'Ü': 'u', 'ü': 'u',
        'Ğ': 'g', 'ğ': 'g',
        'Ç': 'c', 'ç': 'c',
        'Ş': 's', 'ş': 's'
    }
    for k, v in replacements.items():
        text = text.replace(k, v)
    text = text.lower()
    for ch in ['_', '-', '.', '/', '\\', ':', ';', '(', ')', '[', ']']:
        text = text.replace(ch, ' ')
    return " ".join(text.split())

def find_excel_file():
    curr_dir = os.path.dirname(os.path.abspath(__file__))
    desktop = os.path.join(os.path.expanduser("~"), "Desktop")
    
    candidates = [
        os.path.join(curr_dir, "Anbar_Qaligi_Son.xlsx"),
        os.path.join(curr_dir, "Anbar_Qaligi_Son.xls"),
        os.path.join(curr_dir, "Son anbar qaligi.xlsx"),
        os.path.join(curr_dir, "Son anbar qaligi.xls"),
        os.path.join(curr_dir, "Son-Anbar-qaligi.xlsx"),
        os.path.join(curr_dir, "Anbar_Qaligi.xlsx"),
        os.path.join(curr_dir, "Anbar_Qaligi.xls"),
        os.path.join(desktop, "Anbar_Qaligi_Son.xlsx"),
        os.path.join(desktop, "Anbar_Qaligi_Son.xls"),
        os.path.join(desktop, "Son anbar qaligi.xlsx"),
    ]
    
    # Check all candidate paths and also look for recently exported Mikro files
    all_found = []
    for c in candidates:
        if os.path.exists(c):
            all_found.append(c)

    for search_dir in [curr_dir, desktop]:
        try:
            for f in os.listdir(search_dir):
                if f.startswith("~$") or f.endswith(".bak") or "netice" in f.lower() or "sayim" in f.lower() or "vozvrat" in f.lower():
                    continue
                if f.lower().endswith((".xlsx", ".xls")):
                    f_norm = normalize_header(f)
                    if "anbar" in f_norm or "qaliq" in f_norm or f.lower().startswith("grr"):
                        full_p = os.path.join(search_dir, f)
                        if full_p not in all_found:
                            all_found.append(full_p)
        except Exception:
            pass

    if all_found:
        # Sort by last modification time, newest first!
        all_found.sort(key=lambda x: os.path.getmtime(x), reverse=True)
        return all_found[0]

    return os.path.join(curr_dir, "Anbar_Qaligi_Son.xlsx")

EXCEL_FILE = find_excel_file()

barkod_synonyms = [
    'barkod', 'barkkod', 'barcode', 'strixkod', 'strix-kod', 'strix_kod',
    'ean', 'shtrihkod', 'штрихкод', 'штрих-код', 'bar_code',
    'sh_kod', 'bar_kod', 'barkod_no', 'barkkod_no',
    'sto_kategori_kodu', 'sto_barkod', 'stok_barkod', 'barkodu'
]

kod_synonyms = [
    'kod', 'kodu', 'product_code', 'mal_kodu', 'mehsul_kodu',
    'kod_mehsul', 'kod_mal', 'код', 'артикул', 'artikul', 'item_code', 'item_id',
    'sto_kod', 'sto_kodu', 'stok_kodu'
]

brend_synonyms = [
    'brend', 'brand', 'marka', 'istehsalci', 'производитель',
    'фирма', 'firma', 'vendor', 'manufacturer', 'malin_markasi',
    'taminatci', 'supplier',
    'sto_uretici_kodu', 'sto_marka', 'sto_marka_kodu', 'uretici'
]

adi_synonyms = [
    'mehsulun adi', 'mehsulun_adi', 'malin adi', 'malin_adi',
    'adi', 'name', 'mehsul', 'description', 'nomenklatura',
    'наименование', 'название', 'товар', 'urun_adi', 'tam_adi',
    'mehsul_adi', 'item_name', 'aciglama',
    'sto_isim', 'sto_adi', 'stok_adi'
]

qaliq_synonyms = [
    'anbar qaligi', 'anbar_qaligi', 'anbar qaliq', 'anbar', 'shemkir anbar',
    'qaliq', 'stock', 'sistem qaligi',
    'sistem_qaligi', 'miqdar', 'sayi', 'say', 'qaliq_miqdari', 'остаток',
    'количество', 'stok_miktari', 'stok', 'sto_stok', 'balance', 'qty',
    'quantity', 'son_qaliq', 'tek_qaliq', 'mevcut'
]

qiymet_synonyms = [
    'mehsulun qiymeti', 'mehsulun_qiymeti', 'qiymet', 'qiymeti',
    'price', 'satis_qiymeti', 'satis qiymeti', 'satis_qiymet', 'satis qiymet',
    'satiş qiyməti', 'satiş qiymət', 'maya_qiymeti', 'maya qiymeti', 'цена',
    'стоимость', 'fiyat', 'sto_fiyat', 'cost', 'unit_price', 'qiymat', 'mebleg',
    'perakende', 'pərakəndə', 'retail', 'qiymet azn', 'qiymeti azn',
    'qiymet (azn)', 'qiymeti (azn)'
]

def find_col_index(headers_map, synonyms, exclude_indices=None):
    if exclude_indices is None:
        exclude_indices = set()
    for syn in synonyms:
        norm_syn = normalize_header(syn)
        if norm_syn in headers_map:
            col_idx = headers_map[norm_syn]
            if col_idx not in exclude_indices:
                return col_idx
    for syn in synonyms:
        norm_syn = normalize_header(syn)
        for h_key, col_idx in headers_map.items():
            if col_idx in exclude_indices:
                continue
            if any(k in norm_syn for k in ['kod', 'artikul', 'item_code']) and 'barkod' in h_key:
                continue
            if 'barkod' in norm_syn and any(k == h_key for k in ['kod', 'kodu']):
                continue
            if norm_syn in h_key or h_key in norm_syn:
                return col_idx
    return None

def parse_num(val):
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(" ", "").replace("\xa0", "").replace(",", ".")
    try:
        return float(s)
    except ValueError:
        return 0.0

def sync_excel_to_db(filepath):
    if not os.path.exists(filepath):
        print(f"[XETA] Fayl tapılmadı: {filepath}")
        return False

    print(f"\n[OKUNUR] Fayl oxunur: {os.path.basename(filepath)}...")
    
    products_data = []
    seen = set()

    try:
        import pandas as pd
        df = pd.read_excel(filepath, dtype=str)
        headers = {}
        for col_idx, col_name in enumerate(df.columns):
            if col_name is not None and not str(col_name).startswith("Unnamed"):
                headers[normalize_header(str(col_name))] = col_idx

        barkod_col_idx = find_col_index(headers, barkod_synonyms)
        kod_col_idx = find_col_index(headers, kod_synonyms, exclude_indices={barkod_col_idx} if barkod_col_idx is not None else set())

        if barkod_col_idx is None and kod_col_idx is not None:
            barkod_col_idx = kod_col_idx
            kod_col_idx = None

        brend_col_idx = find_col_index(headers, brend_synonyms)
        adi_col_idx = find_col_index(headers, adi_synonyms, exclude_indices={brend_col_idx} if brend_col_idx is not None else set())
        if brend_col_idx is None:
            brend_col_idx = adi_col_idx

        anbar_qaligi_col_idx = find_col_index(headers, qaliq_synonyms)
        qiymet_col_idx = find_col_index(headers, qiymet_synonyms)

        if anbar_qaligi_col_idx is None or barkod_col_idx is None:
            print(f"[XETA] Vacib sütunlar tapılmadı! Barkod sütunu: {barkod_col_idx}, Qalıq sütunu: {anbar_qaligi_col_idx}")
            return False

        col_names = df.columns
        b_name = col_names[barkod_col_idx]
        k_name = col_names[kod_col_idx] if kod_col_idx is not None else None
        br_name = col_names[brend_col_idx] if brend_col_idx is not None else None
        ad_name = col_names[adi_col_idx] if adi_col_idx is not None else None
        q_name = col_names[anbar_qaligi_col_idx]
        p_name = col_names[qiymet_col_idx] if qiymet_col_idx is not None else None

        for _, row in df.iterrows():
            b_val = str(row[b_name]).strip() if pd.notna(row[b_name]) else ""
            if b_val.endswith(".0"): b_val = b_val[:-2]

            kod_val = ""
            if k_name and pd.notna(row[k_name]):
                kod_val = str(row[k_name]).strip()
                if kod_val.endswith(".0"): kod_val = kod_val[:-2]

            barcode = b_val if b_val else kod_val
            if not barcode or barcode.lower() in ('nan', 'none', 'cəmi', 'cemi', 'total'):
                continue

            if barcode in seen:
                continue
            seen.add(barcode)

            brend_val = str(row[br_name]).strip() if br_name and pd.notna(row[br_name]) else "Naməlum"
            adi_val = str(row[ad_name]).strip() if ad_name and pd.notna(row[ad_name]) else ""
            qaliq = parse_num(row[q_name])
            qiymet = parse_num(row[p_name]) if p_name else 0.0

            products_data.append((barcode, kod_val, brend_val, adi_val, qaliq, qiymet))

    except Exception as e:
        print(f"[XETA] Excel faylını açmaq mümkün olmadı (bəlkə başqa proqramda açıqdır?): {e}")
        return False

    print(f"[MELUMAT] Excel-də {len(products_data)} unikal məhsul aşkar edildi. Bulud bazasına qoşulur...")

    try:
        from psycopg2.extras import execute_batch
        conn = psycopg2.connect(DATABASE_URL)
        cur = conn.cursor()

        # 1. Update existing products' stock, price, brand, name, code without touching counts!
        update_data = [
            (qaliq, qiymet, brend, adi, kod, barcode)
            for barcode, kod, brend, adi, qaliq, qiymet in products_data
        ]
        update_query = """
            UPDATE products 
            SET qaliq = %s, qiymet = %s,
                brend = COALESCE(NULLIF(%s, ''), brend),
                adi = COALESCE(NULLIF(%s, ''), adi),
                kod = COALESCE(NULLIF(%s, ''), kod)
            WHERE barcode = %s
        """
        execute_batch(cur, update_query, update_data, page_size=300)

        # 2. Insert any brand new products not yet present in database
        insert_data = [
            (barcode, kod, brend, adi, qaliq, qiymet)
            for barcode, kod, brend, adi, qaliq, qiymet in products_data
        ]
        insert_query = """
            INSERT INTO products (barcode, kod, brend, adi, qaliq, qiymet, yeni, operator, order_num)
            VALUES (%s, %s, %s, %s, %s, %s, NULL, '', 0)
            ON CONFLICT (barcode) DO NOTHING
        """
        execute_batch(cur, insert_query, insert_data, page_size=300)

        conn.commit()
        cur.close()
        conn.close()

        print(f"[UGURLU] ✅ Sinxronizasiya tamamlandı! {len(products_data)} məhsul Mikro ilə yeniləndi.")
        print(f"         - QEYD: Operatorların mövcud sayımları və jurnalları 100% toxunulmaz qorundu.\n")
        return True
    except Exception as e:
        print(f"[XETA] Verilənlər bazası ilə sinxronizasiyada xəta baş verdi: {e}")
        return False

def main():
    print("=" * 65)
    print("     MIKRO ANBAR QALIQLARI - AVTOMATIK SINXRONIZATOR")
    print("=" * 65)
    print(f"İzlənən fayl: {EXCEL_FILE}")
    print("Rejim: Hər 15 dəqiqədən bir və ya fayl dəyişdikdə avtomatik yenilənmə")
    print("Durdurmaq üçün: Ctrl + C sıxın\n")

    # Initial sync
    last_mtime = None
    if os.path.exists(EXCEL_FILE):
        last_mtime = os.path.getmtime(EXCEL_FILE)
        sync_excel_to_db(EXCEL_FILE)
    else:
        print(f"[XEBERDARLIQ] '{os.path.basename(EXCEL_FILE)}' hələlik tapılmadı. Fayl qovluğa düşən kimi sinxronizasiya başlayacaq...")

    try:
        while True:
            time.sleep(10)
            active_file = find_excel_file()
            if os.path.exists(active_file):
                try:
                    curr_mtime = os.path.getmtime(active_file)
                    if last_mtime is None or curr_mtime != last_mtime:
                        time.sleep(2)
                        print(f"\n[{time.strftime('%H:%M:%S')}] Dəyişiklik aşkar edildi ({os.path.basename(active_file)})! Yenilənmə aparılır...")
                        if sync_excel_to_db(active_file):
                            last_mtime = os.path.getmtime(active_file)
                except Exception as ex:
                    pass
    except KeyboardInterrupt:
        print("\nSinxronizator dayandırıldı.")

if __name__ == "__main__":
    if len(sys.argv) > 1 and sys.argv[1] == "--once":
        sync_excel_to_db(EXCEL_FILE)
    else:
        main()
