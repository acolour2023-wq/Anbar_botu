# -*- coding: utf-8 -*-
import os
import json
import re
import time
import base64
import requests
from io import BytesIO
from datetime import datetime
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    from PIL import Image, ImageOps
    HAS_PIL = True
except ImportError:
    HAS_PIL = False

_DEFAULT_KEY = base64.b64decode("QVEuQWI4Uk42S0h3WVJINkl6YTQ1bFJZcTE0eklFZW9xMFFGeXJSeE9TNmlWYlNadFZaM0E=").decode("utf-8")
GEMINI_API_KEY = os.environ.get("GEMINI_API_KEY", _DEFAULT_KEY)

# Yüksək tələbat (503 / 429) zamanı avtomatik keçid ediləcək modellər siyahısı
FALLBACK_MODELS = [
    "gemini-flash-lite-latest",
    "gemini-2.5-flash",
    "gemini-3.5-flash"
]

def safe_float(val, default=0.0):
    """Ədədləri təhlükəsiz float formatına çevirir (vergül və nöqtə fərqini aradan qaldırır)."""
    if val is None:
        return default
    if isinstance(val, (int, float)):
        return float(val)
    val_str = str(val).strip().replace(" ", "").replace(",", ".")
    try:
        return float(val_str)
    except (ValueError, TypeError):
        return default

def clean_artikl_code(val):
    """Artikl dəyərini normallaşdırır: yalnız real rəqəmsal mal kodlarını (4-6 rəqəmli) saxlayır, qalan hallarda 'KOD TAPILMADI' qaytarır."""
    v = str(val or "").strip()
    if v.isdigit() and len(v) in (4, 5, 6):
        return v
    return "KOD TAPILMADI"

def validate_anbar_for_vozvrat(anbar_name, bolge=None):
    """
    Şəmkir üzrə anbar yoxlaması:
    Anbar 3 yerə bölünür:
      1. SHEMKIR YARARSIZ MALLAR ANBARI (Sistemə YALNIZ bu qəbul olunmalıdır)
      2. SHEMKIR ANBARI (Qadağandır - Dərhal xəbərdar et)
      3. SHEMKIR SIT ANBARI (Qadağandır - Dərhal xəbərdar et)
    """
    if not anbar_name:
        return True, ""
        
    clean = str(anbar_name).upper().strip()
    clean = clean.replace("Ə", "E").replace("İ", "I").replace("Ş", "S").replace("Ö", "O").replace("Ü", "U").replace("Ç", "C").replace("Ğ", "G")
    
    # Şəmkir anbarı aşkarlandıqda
    if "SHEMKIR" in clean or "SEMKIR" in clean:
        if "YARARSIZ" not in clean:
            if "SIT" in clean:
                return False, (
                    f"Fakturanın sağ yuxarı küncündə anbar: '{anbar_name}' (SİT ANBARI) qeyd olunub!\n\n"
                    f"Bizim siyahısını hazırlamalı olduğumuz anbar SIRF 'SHEMKIR YARARSIZ MALLAR ANBARI'-dır! "
                    f"Bu faktura qəbul edilmədi."
                )
            else:
                return False, (
                    f"Fakturanın sağ yuxarı küncündə anbar: '{anbar_name}' qeyd olunub!\n\n"
                    f"Bu xarab/yararsız mallar anbarı deyil. Bizim siyahıya YALNIZ 'SHEMKIR YARARSIZ MALLAR ANBARI' qəbul edilir! "
                    f"Bu faktura qəbul edilmədi."
                )
    return True, ""

def optimize_image_for_ai(image_bytes, max_dim=2048, quality=85):
    """Telefon kamerasından çəkilən böyük şəkilləri optimallaşdırır, AI emal sürətini 5x artırır."""
    if not HAS_PIL:
        return image_bytes, "image/jpeg"
    try:
        img = Image.open(BytesIO(image_bytes))
        try:
            img = ImageOps.exif_transpose(img)
        except Exception:
            pass
            
        if img.mode in ("RGBA", "P"):
            img = img.convert("RGB")
            
        w, h = img.size
        if max(w, h) > max_dim:
            scale = max_dim / float(max(w, h))
            new_w = int(w * scale)
            new_h = int(h * scale)
            img = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
            
        buf = BytesIO()
        img.save(buf, format="JPEG", quality=quality, optimize=True)
        return buf.getvalue(), "image/jpeg"
    except Exception as e:
        print(f"Sekil optimallasdirma xetasi: {e}")
        return image_bytes, "image/jpeg"

def init_vozvrat_db(execute_query_func, is_postgres=False):
    id_type = "SERIAL PRIMARY KEY" if is_postgres else "INTEGER PRIMARY KEY AUTOINCREMENT"
    
    execute_query_func(f"""CREATE TABLE IF NOT EXISTS vozvrat_fakturalar (
        id {id_type},
        faktura_no TEXT UNIQUE,
        anbar TEXT,
        page_count INTEGER DEFAULT 1,
        tarix TEXT,
        bolge TEXT,
        temsilci TEXT,
        temsilci_kod TEXT,
        alici TEXT,
        unvan TEXT,
        teslimatci TEXT,
        toplam_miqdar REAL DEFAULT 0,
        cemi_qiymet REAL DEFAULT 0,
        endirimi REAL DEFAULT 0,
        yekun_mebleg REAL DEFAULT 0,
        sekil_path TEXT,
        sekil_base64 TEXT,
        operator TEXT,
        created_at TIMESTAMP DEFAULT CURRENT_TIMESTAMP
    )""")

    execute_query_func(f"""CREATE TABLE IF NOT EXISTS vozvrat_mallar (
        id {id_type},
        faktura_id INTEGER,
        faktura_no TEXT,
        bolge TEXT,
        artikl TEXT,
        barkod TEXT,
        malin_adi TEXT,
        miqdar REAL DEFAULT 0,
        qiymet REAL DEFAULT 0,
        endirim_faiz REAL DEFAULT 0,
        endirimli_qiymet REAL DEFAULT 0,
        cem REAL DEFAULT 0
    )""")
    
    # Mövcud bazalar üçün sütunların təhlükəsiz əlavəsi
    if is_postgres:
        try:
            execute_query_func("ALTER TABLE vozvrat_fakturalar ADD COLUMN IF NOT EXISTS anbar TEXT")
            execute_query_func("ALTER TABLE vozvrat_fakturalar ADD COLUMN IF NOT EXISTS page_count INTEGER DEFAULT 1")
            execute_query_func("ALTER TABLE vozvrat_fakturalar ADD COLUMN IF NOT EXISTS sekil_base64 TEXT")
            execute_query_func("ALTER TABLE vozvrat_mallar ADD COLUMN IF NOT EXISTS layihe TEXT")
        except Exception:
            pass
    else:
        try:
            execute_query_func("ALTER TABLE vozvrat_fakturalar ADD COLUMN anbar TEXT")
        except Exception:
            pass
        try:
            execute_query_func("ALTER TABLE vozvrat_fakturalar ADD COLUMN page_count INTEGER DEFAULT 1")
        except Exception:
            pass
        try:
            execute_query_func("ALTER TABLE vozvrat_fakturalar ADD COLUMN sekil_base64 TEXT")
        except Exception:
            pass
        try:
            execute_query_func("ALTER TABLE vozvrat_mallar ADD COLUMN layihe TEXT")
        except Exception:
            pass

def parse_vozvrat_invoice_image(images_data, mime_type="image/jpeg", manual_bolge=None):
    """
    Faktura şəkillərini oxuyur.
    Tək bir şəkil və ya çoxsəhifəli (bir neçə vərəq) faktura şəkilləri siyahısını qəbul edir.
    """
    # Gələn şəkilləri vahid siyahıya salırıq: [(bytes, mime_type), ...]
    images_list = []
    if isinstance(images_data, list):
        for item in images_data:
            if isinstance(item, tuple):
                images_list.append(item)
            elif isinstance(item, dict):
                images_list.append((item.get("bytes"), item.get("mime_type", "image/jpeg")))
            else:
                images_list.append((item, mime_type))
    else:
        images_list.append((images_data, mime_type))
        
    num_pages = len(images_list)
    print(f"[Gemini AI] Faktura analizi baslayir: Cemi {num_pages} vereq/sekil...")

    prompt = f"""Sen pesekar anbar fakturalari uzre ixtisaslasmis AI asistentsen.
Sekillerde Doregroup MMC-ye mexsus QAYTARMA AKTI (Vozvrat fakturasi) eks olunub.
Fakturanin sekillerini diqqetle, her bir setirini ve reqemini hec bir sehvsiz oxu ve asagidaki JSON formatinda qaytar.

XUSUSILE VACIB QAYDALAR:
1. CƏDVƏLİN 1-Cİ SƏTRİ VƏ S/S NƏZARƏTİ (ÇOX VACİB):
   - Fakturalarda 'S/S' (Sıra Sayı) sütununda nömrələnmə (1, 2...) yazılmaya bilər, sütun boş ola bilər.
   - Cədvəl başlığının ('S/S', 'Layihe', 'Malın Kodu', 'Malın Adı', 'Ədəd', 'Qiymət', 'Məbləğ') DƏRHAL ALTINDAKI İLK MALI HEÇ VAXT BURAXMA! 1-ci sətir mütləq daxil edilməlidir!
   - "mallar" siyahısındakı malların "miqdar" cəmi fakturanın altındakı "toplam_miqdar" ilə TAM EYNİ OLMALIDIR!

2. ÇOXVƏRƏQLİ FAKTURA NƏZARƏTİ:
   Təqdim olunan şəkillər eyni fakturanın {num_pages} vərəqindən (səhifəsindən) ibarətdir.
   - Bütün vərəqlərdəki mallar cədvəlini ardıcıl olaraq vahid "mallar" siyahısında birləşdir.
   - Heç bir sətri buraxma və təkrarlama, hər bir səhifədəki bütün malları tam daxil et.
   - Faktura başlığını (Faktura №, Anbar, Tarix, Satış Təmsilçisi, Cari / Alıcı) 1-ci vərəqdən dəqiq götür.
   - Yekun cəmləri (toplam_miqdar, cemi_qiymet, endirimi, yekun_mebleg) sonuncu vərəqdəki yekun sətirlərindən və ya bütün malların cəmindən dəqiqləşdir.

3. ANBAR TƏYİNATI:
   Fakturanın 1-ci vərəqinin sağ yuxarı küncündə (və ya başlıq hissəsində) yerləşən 'Anbar:' sahəsini DƏQİQ OXU.
   Adətən orada: 'SHEMKIR YARARSIZ MALLAR ANBARI', 'SHEMKIR ANBARI' və ya 'SHEMKIR SIT ANBARI' yazılır.
   Bu dəyəri JSON-da "anbar" açarına tam dəqiq yaz.

YALNIZ VE YALNIZ JSON QAYTAR. Markdown istifade etme, birbasa saf JSON string qaytar.

JSON Strukturu:
{{
  "faktura_no": "SM404-422",
  "anbar": "SHEMKIR YARARSIZ MALLAR ANBARI",
  "tarix": "02.11.2026",
  "bolge": "Şəmkir" ve ya "Gəncə",
  "temsilci": "Nurlan Həsənov 0516322224",
  "temsilci_kod": "5700179",
  "alici": "Cinarli kendi Sizin market-404",
  "unvan": "",
  "teslimatci": "",
  "toplam_miqdar": 4.00,
  "cemi_qiymet": 12.80,
  "endirimi": 1.28,
  "yekun_mebleg": 11.52,
  "mallar": [
    {{
      "ss": 1,
      "artikl": "_VAXTI_BITMIS",
      "barkod": "3800708230146",
      "malin_adi": "Miss-Magic 113 бургунд 5.2",
      "miqdar": 4.0,
      "qiymet": 3.20,
      "endirim_faiz": 10.0,
      "endirimli_qiymet": 2.88,
      "cem": 11.52
    }}
  ]
}}

Qaydalar:
1. Butun reqemleri noqte (.) ile float kimi yaz (meselen 12.80, 4.0).
2. Barkod ve artikllari metn (string) kimi saxla. Eger 'Malın Kodu' 13 reqemli barkoddursa onu 'barkod' sahesine yaz.
3. CƏDVƏLİN 1-Cİ SƏTRİ VƏ S/S NƏZARƏTİ:
   - Fakturalarda 'S/S' (Sıra Sayı) sütununda nömrələnmə (1, 2...) yazılmaya bilər, sütun boş ola bilər.
   - Cədvəl başlığının ('S/S', 'Layihe', 'Malın Kodu', 'Malın Adı', 'Ədəd', 'Qiymət', 'Məbləğ') DƏRHAL ALTINDAKI İLK MALI HEÇ VAXT BURAXMA! 1-ci sətir mütləq daxil edilməlidir!
4. RİYAZİ YOXLAŞDIRMA (KORREKSİYA):
   - "mallar" siyahısındakı bütün malların "miqdar" cəmi fakturanın altındakı "toplam_miqdar" ilə TAM EYNİ OLMALIDIR!
   - "mallar" siyahısındakı hər bir malın "qiymet * miqdar" cəmi fakturanın altındakı "cemi_qiymet" ilə TAM EYNİ OLMALIDIR!
   - Əgər malların cəmi fakturanın yekun miqdar və ya cəmindən azdırsa, deməli hansısa sətri (xüsusən 1-ci sətri) buraxmısan, cədvələ yenidən diqqətlə bax və bütün sətirləri çıxar!
5. "bolge" sahesine malin HANSI BÖLGƏDƏN (müştəridən/mağazadan) gəldiyini yaz: Gəncə, Goranboy, Göygöl, Samux, Yevlax, Mingəçevir mağazası/ünvanı və ya Elvin/Qulam kimi Gəncə təmsilçisidirsə "Gəncə"; Şəmkir, Tovuz, Qazax, Ağstafa, Gədəbəy mağazası/ünvanı və ya Nurlan/Ruzi/Ziya kimi Şəmkir təmsilçisidirsə "Şəmkir". DİQQƏT: Faktura nömrəsində "26SMK" yazılmasına və ya sağ yuxarı küncdəki anbar adına baxıb aldanma, çünki Gəncə malları da "26SMK" nömrəsi ilə Şəmkir anbarına gələ bilir! Sırf Ünvana, Alıcıya və Satış Təmsilçisinə bax!
6. Sag yuxari kuncdeki 'Anbar:' sahesini hec vaxt bos buraxma, 'anbar' acarina yaz."""

    # Bütün vərəqləri optimallaşdırıb API hissələrinə (parts) əlavə edirik
    parts = [{"text": prompt}]
    for raw_bytes, raw_mime in images_list:
        opt_bytes, opt_mime = optimize_image_for_ai(raw_bytes, max_dim=1600, quality=80)
        b64_image = base64.b64encode(opt_bytes).decode('utf-8')
        parts.append({
            "inline_data": {
                "mime_type": opt_mime,
                "data": b64_image
            }
        })

    payload = {
        "contents": [{"parts": parts}],
        "generationConfig": {
            "temperature": 0.1,
            "responseMimeType": "application/json"
        }
    }
    
    headers = {"Content-Type": "application/json"}
    
    last_error_details = []
    data = None
    
    for model_name in FALLBACK_MODELS:
        url = f"https://generativelanguage.googleapis.com/v1beta/models/{model_name}:generateContent?key={GEMINI_API_KEY}"
        
        for attempt in range(2):
            try:
                print(f"[Gemini AI] Model yoxlanilir: {model_name} (Cehd #{attempt + 1}, {num_pages} vereq)...")
                resp = requests.post(url, json=payload, headers=headers, timeout=25)
                
                if resp.status_code == 200:
                    res_json = resp.json()
                    candidates = res_json.get("candidates", [])
                    if not candidates:
                        raise Exception("Gemini cavabinda hec bir netice tapilmadi.")
                    
                    text = candidates[0]["content"]["parts"][0]["text"].strip()
                    if text.startswith("```"):
                        text = re.sub(r"^```[a-zA-Z]*\n?", "", text)
                        text = re.sub(r"\n?```$", "", text)
                    text = text.strip()
                    
                    try:
                        data = json.loads(text)
                    except json.JSONDecodeError:
                        match = re.search(r"\{.*\}", text, re.DOTALL)
                        if match:
                            data = json.loads(match.group(0))
                        else:
                            raise Exception("Modelden qayidan metn JSON formatinda deyil.")
                            
                    print(f"[Gemini AI] Ugurlu netice alindi! Model: {model_name} ({len(data.get('mallar', []))} mal setri)")
                    break
                    
                if resp.status_code in (503, 429, 500, 502, 504):
                    err_info = f"{model_name} ({resp.status_code})"
                    last_error_details.append(err_info)
                    print(f"[Gemini AI] {model_name} muveqqeti mesguldur ({resp.status_code})...")
                    time.sleep(1.2 * (attempt + 1))
                    continue
                else:
                    err_info = f"{model_name} ({resp.status_code})"
                    last_error_details.append(err_info)
                    break
            except requests.exceptions.RequestException as e:
                last_error_details.append(f"{model_name} (Sebeke: {str(e)})")
                time.sleep(1)
                continue
                
        if data is not None:
            break

    if data is None:
        err_str = ", ".join(last_error_details[-3:])
        raise Exception(
            "Google AI serverləri hal-hazırda həddindən artıq məşğuldur (503). "
            f"Sistem alternativ modelləri ({err_str}) yoxladı. "
            "Zəhmət olmasa bir neçə saniyə sonra yenidən cəhd edin."
        )

    # Məlumatların təmizlənməsi (Malın gəldiyi bölgə)
    def _norm_az(s):
        s = str(s or "").strip().lower().replace("\u0307", "")
        for src, dst in [("ş", "s"), ("ə", "e"), ("ç", "c"), ("ğ", "g"), ("ö", "o"), ("ü", "u"), ("ı", "i")]:
            s = s.replace(src, dst)
        return s

    gence_addr_keys = ["gence", "goranboy", "goygol", "samux", "mingecevir", "naftalan", "yevlax", "nizami", "kepez"]
    semkir_addr_keys = ["semkir", "tovuz", "qazax", "gedebey", "agstafa", "qovlar", "zeyem", "deller"]

    gence_rep_keys = ["elvin", "qulam", "kraska", "252 03 17", "483 88 81"]
    semkir_rep_keys = ["nurlan", "ruzi", "ziya", "516322224", "632 22 24", "366 83", "709-13-13", "709 13 13"]

    unvan_n = _norm_az(data.get("unvan"))
    alici_n = _norm_az(data.get("alici"))
    tem_n = _norm_az(data.get("temsilci"))
    tem_kod = str(data.get("temsilci_kod") or "").strip()
    combined_n = f"{unvan_n} {alici_n} {tem_n}"
    raw_bolge_n = _norm_az(data.get("bolge"))
    fno_n = _norm_az(data.get("faktura_no"))

    if manual_bolge and manual_bolge in ["Şəmkir", "Gəncə"]:
        data["bolge"] = manual_bolge
    elif any(k in unvan_n for k in gence_addr_keys):
        data["bolge"] = "Gəncə"
    elif any(k in unvan_n for k in semkir_addr_keys):
        data["bolge"] = "Şəmkir"
    elif any(k in combined_n for k in gence_addr_keys + gence_rep_keys) and not any(k in combined_n for k in semkir_addr_keys + semkir_rep_keys):
        data["bolge"] = "Gəncə"
    elif any(k in combined_n for k in semkir_addr_keys + semkir_rep_keys) and not any(k in combined_n for k in gence_addr_keys + gence_rep_keys):
        data["bolge"] = "Şəmkir"
    elif tem_kod.startswith("2000"):
        data["bolge"] = "Gəncə"
    elif "gence" in raw_bolge_n:
        data["bolge"] = "Gəncə"
    elif "semkir" in raw_bolge_n:
        data["bolge"] = "Şəmkir"
    elif "gn" in fno_n:
        data["bolge"] = "Gəncə"
    else:
        data["bolge"] = "Şəmkir" if "sm" in fno_n else "Gəncə"
        
    data["anbar"] = str(data.get("anbar") or "").strip()
    data["page_count"] = num_pages
    
    # Ədədi dəyərləri təhlükəsiz float-a çeviririk
    data["toplam_miqdar"] = safe_float(data.get("toplam_miqdar"))
    data["cemi_qiymet"] = safe_float(data.get("cemi_qiymet"))
    data["endirimi"] = safe_float(data.get("endirimi"))
    data["yekun_mebleg"] = safe_float(data.get("yekun_mebleg"))

    # AVTOMATİK RİYAZİ BALANS VƏ İTMİŞ SƏTİRLƏRİN BƏRPASI (RECONCILIATION)
    mallar_list = data.get("mallar", []) if isinstance(data.get("mallar"), list) else []
    calc_qty = sum(safe_float(m.get("miqdar")) for m in mallar_list)
    toplam_qty = data["toplam_miqdar"]
    calc_gross = sum(safe_float(m.get("miqdar")) * safe_float(m.get("qiymet")) for m in mallar_list)
    cemi_gross = data["cemi_qiymet"]

    # Əgər fakturanın yekun miqdar və ya cəmi çıxarılmış mallardan artıqdırsa (məsələn, 1-ci sətir buraxılıbsa):
    if (toplam_qty > 0 and abs(calc_qty - toplam_qty) > 0.05) or (cemi_gross > 0 and abs(calc_gross - cemi_gross) > 0.10):
        print(f"[Gemini AI] DİQQƏT: Faktura cədvəlində çatışmazlıq aşkarlandı! Çıxarılan: {calc_qty} ədəd, {calc_gross:.2f} AZN | Yekun: {toplam_qty} ədəd, {cemi_gross:.2f} AZN. Bərpa edilir...")
        reconcile_prompt = f"""DİQQƏT: Fakturanın cədvəlindən mal buraxılıb!
Sən fakturanın yekununu 'toplam_miqdar: {toplam_qty}', 'cemi_qiymet: {cemi_gross}' çıxarmısan.
Lakin mallar siyahısında cəmi {len(mallar_list)} sətir mal var və onların cəmi {calc_qty} ədəd, {calc_gross:.2f} AZN edir!
Fakturanın cədvəlində tam {toplam_qty - calc_qty:.2f} ədəd və {cemi_gross - calc_gross:.2f} AZN dəyərində MAL ÇATIŞMIR!
Çox güman ki, cədvəl başlığının ('S/S', 'Layihe', 'Malın Kodu', 'Malın Adı', 'Ədəd', 'Qiymət') DƏRHAL ALTINDAKI 1-Cİ SƏTRİ buraxmısan (çünki S/S sütunu boş ola bilər).
Zəhmət olmasa cədvələ yenidən diqqətlə bax və BÜTÜN mallar cədvəlini (xüsusən ilk sətri) tam olaraq JSON formatında 'mallar' siyahısında qaytar.
JSON strukturu: {{ "mallar": [ {{ "ss": 1, "artikl": "kod", "barkod": "barkod", "malin_adi": "ad", "miqdar": 1.0, "qiymet": 4.95, "cem": 4.95 }} ] }}"""

        rec_payload = {
            "contents": [{"parts": [{"text": reconcile_prompt}] + [p for p in parts[1:]]}],
            "generationConfig": {"temperature": 0.0, "responseMimeType": "application/json"}
        }
        for rec_model in ["gemini-2.5-flash", "gemini-flash-lite-latest", "gemini-3.5-flash"]:
            try:
                rec_url = f"https://generativelanguage.googleapis.com/v1beta/models/{rec_model}:generateContent?key={GEMINI_API_KEY}"
                rec_resp = requests.post(rec_url, json=rec_payload, headers=headers, timeout=25)
                if rec_resp.status_code == 200:
                    r_text = rec_resp.json().get("candidates", [{}])[0].get("content", {}).get("parts", [{}])[0].get("text", "").strip()
                    if r_text.startswith("```"):
                        r_text = re.sub(r"^```[a-zA-Z]*\n?", "", r_text)
                        r_text = re.sub(r"\n?```$", "", r_text).strip()
                    rec_data = json.loads(r_text)
                    new_mallar = rec_data.get("mallar", []) if isinstance(rec_data.get("mallar"), list) else []
                    new_qty = sum(safe_float(m.get("miqdar")) for m in new_mallar)
                    if len(new_mallar) > len(mallar_list) or abs(new_qty - toplam_qty) < abs(calc_qty - toplam_qty):
                        print(f"[Gemini AI] Çatışmayan mallar uğurla bərpa edildi: Əvvəl {len(mallar_list)} mal, indi {len(new_mallar)} mal.")
                        data["mallar"] = new_mallar
                        mallar_list = new_mallar
                        break
            except Exception as rec_err:
                print(f"[Gemini AI] Reconcile cəhdi {rec_model} xətası:", rec_err)

    # Ümumi faktura endirim faizini hesablayırıq
    cemi_q = data["cemi_qiymet"]
    endirim_azn = data["endirimi"]
    overall_disc_pct = 0.0
    if cemi_q > 0 and endirim_azn > 0:
        overall_disc_pct = round((endirim_azn / cemi_q) * 100, 2)

    if "mallar" in data and isinstance(data["mallar"], list):
        for m in data["mallar"]:
            m["miqdar"] = safe_float(m.get("miqdar"))
            m["qiymet"] = safe_float(m.get("qiymet"))
            m_disc = safe_float(m.get("endirim_faiz"))
            if m_disc == 0 and overall_disc_pct > 0:
                m["endirim_faiz"] = overall_disc_pct
                m_disc = overall_disc_pct

            cur_eq = safe_float(m.get("endirimli_qiymet"))
            if cur_eq == 0 or cur_eq == m["qiymet"]:
                if m_disc > 0:
                    m["endirimli_qiymet"] = round(m["qiymet"] * (1 - m_disc / 100), 2)
                else:
                    m["endirimli_qiymet"] = m["qiymet"]
            else:
                m["endirimli_qiymet"] = cur_eq

            cur_cem = safe_float(m.get("cem"))
            if cur_cem == 0 or cur_cem == round(m["qiymet"] * m["miqdar"], 2):
                m["cem"] = round(m["endirimli_qiymet"] * m["miqdar"], 2)
            else:
                m["cem"] = cur_cem
            
    return data

def anbar_sort_priority(anbar_name):
    clean = str(anbar_name or "").upper().strip()
    clean = clean.replace("Ə", "E").replace("İ", "I").replace("Ş", "S").replace("Ö", "O").replace("Ü", "U").replace("Ç", "C").replace("Ğ", "G")
    if "YARARSIZ" in clean:
        return (1, "Şəmkir Yararsız Mallar Anbarı")
    elif "SIT" in clean:
        return (3, "Şəmkir SİT Anbarı")
    elif "SHEMKIR" in clean or "SEMKIR" in clean or "YARARLI" in clean:
        return (2, "Şəmkir Yararlı Mallar Anbarı")
    else:
        return (4, anbar_name if anbar_name else "Digər")

def build_vozvrat_excel(fakturalar, mallar):
    # Anbar təhlükəsizlik xəritəsi: Hər bir mala mütləq anbar təyin edirik
    f_map = {f.get("id"): f.get("anbar") for f in fakturalar if f.get("id")}
    f_no_map = {f.get("faktura_no"): f.get("anbar") for f in fakturalar if f.get("faktura_no")}
    for m in mallar:
        if not m.get("anbar"):
            m["anbar"] = f_map.get(m.get("faktura_id")) or f_no_map.get(m.get("faktura_no")) or "SHEMKIR YARARSIZ MALLAR ANBARI"

    # Anbarlara görə çeşidləyirik: Yararsız -> Yararlı -> SİT -> Gəncə / Digər
    mallar = sorted(mallar, key=lambda m: (
        anbar_sort_priority(m.get("anbar"))[0],
        str(m.get("anbar") or ""),
        str(m.get("faktura_no") or ""),
        m.get("id") or 0
    ))
    fakturalar = sorted(fakturalar, key=lambda f: (
        anbar_sort_priority(f.get("anbar"))[0],
        str(f.get("anbar") or ""),
        str(f.get("faktura_no") or ""),
        f.get("id") or 0
    ))
    
    wb = openpyxl.Workbook()
    
    # ----------------------------------------------------
    # VƏRƏQ 1: Bütün Qaytarılan Mallar
    # ----------------------------------------------------
    ws_all = wb.active
    ws_all.title = "Bütün Qaytarılan Mallar"
    ws_all.views.sheetView[0].showGridLines = True
    
    fill_header = PatternFill(start_color="00875A", end_color="00875A", fill_type="solid")
    
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    font_bold = Font(name="Calibri", size=11, bold=True, color="000000")
    font_normal = Font(name="Calibri", size=11, color="000000")
    
    border_cell = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="thin", color="000000")
    )
    border_total = Border(
        left=Side(style="thin", color="000000"),
        right=Side(style="thin", color="000000"),
        top=Side(style="thin", color="000000"),
        bottom=Side(style="double", color="000000")
    )
    
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    align_right = Alignment(horizontal="right", vertical="center")
    
    all_headers = [
        "№", "Faktura №", "Qəbul Edilən Anbar", "Gəldiyi Bölgə", "Tarix", "Satış Təmsilçisi", "Mağaza", 
        "Artikl", "Barkod", "Məhsulun Adı", "Say / Miqdar", "Qiymət (AZN)", 
        "Endirim %", "Endirimli Qiymət", "Cəm (AZN)"
    ]
    
    ws_all.row_dimensions[1].height = 24
    for col_idx, h in enumerate(all_headers, 1):
        cell = ws_all.cell(row=1, column=col_idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell
        
    r_idx = 2
    for idx, m in enumerate(mallar, 1):
        c1 = ws_all.cell(row=r_idx, column=1, value=idx)
        c2 = ws_all.cell(row=r_idx, column=2, value=m.get("faktura_no") or "")
        c3 = ws_all.cell(row=r_idx, column=3, value=m.get("anbar") or "SHEMKIR YARARSIZ MALLAR ANBARI")
        c4 = ws_all.cell(row=r_idx, column=4, value=m.get("bolge") or "")
        c5 = ws_all.cell(row=r_idx, column=5, value=m.get("tarix") or "")
        c6 = ws_all.cell(row=r_idx, column=6, value=m.get("temsilci") or "")
        c7 = ws_all.cell(row=r_idx, column=7, value=m.get("alici") or "")
        artikl_val = clean_artikl_code(m.get("real_kod") or m.get("artikl"))
            
        c8 = ws_all.cell(row=r_idx, column=8, value=artikl_val)
        c9 = ws_all.cell(row=r_idx, column=9, value=str(m.get("barkod") or ""))
        c10 = ws_all.cell(row=r_idx, column=10, value=m.get("malin_adi") or "")
        c11 = ws_all.cell(row=r_idx, column=11, value=float(m.get("miqdar") or 0))
        c12 = ws_all.cell(row=r_idx, column=12, value=float(m.get("qiymet") or 0))
        c13 = ws_all.cell(row=r_idx, column=13, value=float(m.get("endirim_faiz") or 0))
        c14 = ws_all.cell(row=r_idx, column=14, value=float(m.get("endirimli_qiymet") or 0))
        c15 = ws_all.cell(row=r_idx, column=15, value=float(m.get("cem") or 0))
        
        for c in [c1, c2, c4, c5, c8, c9]:
            c.alignment = align_center
        for c in [c3, c6, c7, c10]:
            c.alignment = align_left
        for c in [c11, c12, c13, c14, c15]:
            c.alignment = align_right
            c.number_format = "#,##0.00"
            
        for c in range(1, 16):
            cell = ws_all.cell(row=r_idx, column=c)
            cell.font = font_normal
            cell.border = border_cell
            
        if artikl_val == "KOD TAPILMADI":
            c8.font = Font(name="Calibri", size=11, bold=True, color="DC2626")
            c8.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
            
        r_idx += 1
        
    if mallar:
        ws_all.cell(row=r_idx, column=1, value="CƏMİ").alignment = align_center
        ws_all.cell(row=r_idx, column=11, value=f"=SUM(K2:K{r_idx-1})").alignment = align_right
        ws_all.cell(row=r_idx, column=15, value=f"=SUM(O2:O{r_idx-1})").alignment = align_right
        
        for c in range(1, 16):
            cell = ws_all.cell(row=r_idx, column=c)
            cell.font = font_bold
            cell.border = border_total
            if c in [11, 12, 13, 14, 15]:
                cell.number_format = "#,##0.00"
                
    # DİNAMİK AVTOPADBOR
    for col in ws_all.columns:
        max_len = 0
        col_letter = get_column_letter(col[0].column)
        for cell in col:
            val_str = str(cell.value or '')
            if val_str.startswith('='):
                val_str = "000,000.00"
            elif isinstance(cell.value, float):
                val_str = f"{cell.value:,.2f}"
            max_len = max(max_len, len(val_str))
        ws_all.column_dimensions[col_letter].width = max(max_len + 3.5, 9.0)
        
    # Excel başlıqlarına avtomatik filtr qoyuruq (A1:O cədvəli üçün)
    last_data_row = max(r_idx - 1, 1)
    ws_all.auto_filter.ref = f"A1:O{last_data_row}"
        
    for r in range(2, r_idx + 1):
        ws_all.row_dimensions[r].height = None

    # ----------------------------------------------------
    # VƏRƏQ 2: Ümumi Hesabat
    # ----------------------------------------------------
    ws_summary = wb.create_sheet(title="Ümumi Hesabat")
    ws_summary.views.sheetView[0].showGridLines = True
    
    ws_summary.merge_cells("A1:F1")
    ws_summary["A1"] = "DOREGROUP MMC - BÖLGƏLƏR VƏ ANBARLAR ÜZRƏ VOZVRAT İCMALI"
    ws_summary["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws_summary["A1"].fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    ws_summary["A1"].alignment = align_center
    ws_summary.row_dimensions[1].height = 30
    
    # 1. GƏLDİYİ BÖLGƏLƏR ÜZRƏ İCMAL
    ws_summary.cell(row=3, column=1, value="1. GƏLDİYİ BÖLGƏLƏR ÜZRƏ İCMAL (ŞƏMKİR / GƏNCƏ)").font = font_bold
    sum_headers = ["Gəldiyi Bölgə", "Faktura Sayı", "Toplam Say (ədəd)", "Cəmi Qiymət (AZN)", "Yekun Endirim (AZN)", "Yekun Məbləğ (AZN)"]
    ws_summary.row_dimensions[4].height = 24
    for col_idx, h in enumerate(sum_headers, 1):
        cell = ws_summary.cell(row=4, column=col_idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell
        
    bolge_stats = {
        "Şəmkir": {"say": 0, "miqdar": 0.0, "cemi": 0.0, "endirim": 0.0, "yekun": 0.0}, 
        "Gəncə": {"say": 0, "miqdar": 0.0, "cemi": 0.0, "endirim": 0.0, "yekun": 0.0}
    }
    for f in fakturalar:
        b = f.get("bolge") or "Gəncə"
        if b not in bolge_stats:
            bolge_stats[b] = {"say": 0, "miqdar": 0.0, "cemi": 0.0, "endirim": 0.0, "yekun": 0.0}
        bolge_stats[b]["say"] += 1
        bolge_stats[b]["miqdar"] += float(f.get("toplam_miqdar") or 0)
        bolge_stats[b]["cemi"] += float(f.get("cemi_qiymet") or 0)
        bolge_stats[b]["endirim"] += float(f.get("endirimi") or 0)
        bolge_stats[b]["yekun"] += float(f.get("yekun_mebleg") or 0)
        
    s_row = 5
    for b_name in ["Şəmkir", "Gəncə"]:
        st = bolge_stats.get(b_name, {"say": 0, "miqdar": 0.0, "cemi": 0.0, "endirim": 0.0, "yekun": 0.0})
        ws_summary.cell(row=s_row, column=1, value=b_name).alignment = align_left
        ws_summary.cell(row=s_row, column=2, value=st["say"]).alignment = align_center
        ws_summary.cell(row=s_row, column=3, value=st["miqdar"]).alignment = align_right
        ws_summary.cell(row=s_row, column=4, value=st["cemi"]).alignment = align_right
        ws_summary.cell(row=s_row, column=5, value=st["endirim"]).alignment = align_right
        ws_summary.cell(row=s_row, column=6, value=st["yekun"]).alignment = align_right
        for c in range(1, 7):
            cell = ws_summary.cell(row=s_row, column=c)
            cell.font = font_normal
            cell.border = border_cell
            if c in [3, 4, 5, 6]:
                cell.number_format = "#,##0.00"
        s_row += 1
        
    ws_summary.cell(row=s_row, column=1, value="CƏMİ (BÖLGƏLƏR)").alignment = align_left
    ws_summary.cell(row=s_row, column=2, value=f"=SUM(B5:B{s_row-1})").alignment = align_center
    for c in range(3, 7):
        col_let = get_column_letter(c)
        ws_summary.cell(row=s_row, column=c, value=f"=SUM({col_let}5:{col_let}{s_row-1})").alignment = align_right
        ws_summary.cell(row=s_row, column=c).number_format = "#,##0.00"
    for c in range(1, 7):
        cell = ws_summary.cell(row=s_row, column=c)
        cell.font = font_bold
        cell.border = border_total

    # 2. QƏBUL EDİLƏN ANBARLAR ÜZRƏ İCMAL
    s_row += 3
    ws_summary.cell(row=s_row, column=1, value="2. QƏBUL EDİLƏN ANBARLAR ÜZRƏ İCMAL (3 ANBAR)").font = font_bold
    s_row += 1
    anbar_headers = ["Qəbul Edilən Anbar", "Faktura Sayı", "Toplam Say (ədəd)", "Cəmi Qiymət (AZN)", "Yekun Endirim (AZN)", "Yekun Məbləğ (AZN)"]
    ws_summary.row_dimensions[s_row].height = 24
    for col_idx, h in enumerate(anbar_headers, 1):
        cell = ws_summary.cell(row=s_row, column=col_idx, value=h)
        cell.font = font_header
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_cell

    anbar_stats = {}
    for f in fakturalar:
        raw_anb = f.get("anbar") or "SHEMKIR YARARSIZ MALLAR ANBARI"
        canon_name = anbar_sort_priority(raw_anb)[1]
        if canon_name not in anbar_stats:
            anbar_stats[canon_name] = {"say": 0, "miqdar": 0.0, "cemi": 0.0, "endirim": 0.0, "yekun": 0.0}
        anbar_stats[canon_name]["say"] += 1
        anbar_stats[canon_name]["miqdar"] += float(f.get("toplam_miqdar") or 0)
        anbar_stats[canon_name]["cemi"] += float(f.get("cemi_qiymet") or 0)
        anbar_stats[canon_name]["endirim"] += float(f.get("endirimi") or 0)
        anbar_stats[canon_name]["yekun"] += float(f.get("yekun_mebleg") or 0)

    standard_anbars = [
        "Şəmkir Yararsız Mallar Anbarı",
        "Şəmkir Yararlı Mallar Anbarı",
        "Şəmkir SİT Anbarı"
    ]
    for k in anbar_stats:
        if k not in standard_anbars:
            standard_anbars.append(k)

    a_start = s_row + 1
    s_row += 1
    for a_name in standard_anbars:
        st = anbar_stats.get(a_name, {"say": 0, "miqdar": 0.0, "cemi": 0.0, "endirim": 0.0, "yekun": 0.0})
        ws_summary.cell(row=s_row, column=1, value=a_name).alignment = align_left
        ws_summary.cell(row=s_row, column=2, value=st["say"]).alignment = align_center
        ws_summary.cell(row=s_row, column=3, value=st["miqdar"]).alignment = align_right
        ws_summary.cell(row=s_row, column=4, value=st["cemi"]).alignment = align_right
        ws_summary.cell(row=s_row, column=5, value=st["endirim"]).alignment = align_right
        ws_summary.cell(row=s_row, column=6, value=st["yekun"]).alignment = align_right
        for c in range(1, 7):
            cell = ws_summary.cell(row=s_row, column=c)
            cell.font = font_normal
            cell.border = border_cell
            if c in [3, 4, 5, 6]:
                cell.number_format = "#,##0.00"
        s_row += 1

    ws_summary.cell(row=s_row, column=1, value="CƏMİ (ANBARLAR)").alignment = align_left
    ws_summary.cell(row=s_row, column=2, value=f"=SUM(B{a_start}:B{s_row-1})").alignment = align_center
    for c in range(3, 7):
        col_let = get_column_letter(c)
        ws_summary.cell(row=s_row, column=c, value=f"=SUM({col_let}{a_start}:{col_let}{s_row-1})").alignment = align_right
        ws_summary.cell(row=s_row, column=c).number_format = "#,##0.00"
    for c in range(1, 7):
        cell = ws_summary.cell(row=s_row, column=c)
        cell.font = font_bold
        cell.border = border_total
            
    for col in ws_summary.columns:
        max_l = max(len(str(cell.value or '')) for cell in col)
        col_let = get_column_letter(col[0].column)
        ws_summary.column_dimensions[col_let].width = max(max_l + 4, 15.0)

    # ----------------------------------------------------
    # VƏRƏQ 3+: Fakturalar
    # ----------------------------------------------------
    faktura_mallari = {}
    for m in mallar:
        f_no = m.get("faktura_no") or "Digər"
        if f_no not in faktura_mallari:
            faktura_mallari[f_no] = []
        faktura_mallari[f_no].append(m)
        
    for f in fakturalar:
        f_no = f.get("faktura_no") or "Faktura"
        sheet_title = f_no[:31].replace("/", "_").replace("\\", "_")
        ws_f = wb.create_sheet(title=sheet_title)
        ws_f.views.sheetView[0].showGridLines = True
        
        ws_f.merge_cells("A1:G1")
        ws_f["A1"] = f"QAYTARMA AKTİ № {f_no} ({f.get('anbar') or f.get('bolge', 'Gəncə')})"
        ws_f["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
        ws_f["A1"].fill = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
        ws_f["A1"].alignment = align_center
        ws_f.row_dimensions[1].height = 28
        
        ws_f["A3"] = "Faktura Tarixi:"; ws_f["B3"] = f.get("tarix") or ""
        ws_f["A4"] = "Təyinat Anbarı:"; ws_f["B4"] = f.get("anbar") or "SHEMKIR YARARSIZ MALLAR ANBARI"
        ws_f["A5"] = "Satış Təmsilçisi:"; ws_f["B5"] = f"{f.get('temsilci') or ''} (Kod: {f.get('temsilci_kod') or ''})"
        ws_f["A6"] = "Alıcı (Mağaza):"; ws_f["B6"] = f.get("alici") or ""
        ws_f["A7"] = "Ünvan:"; ws_f["B7"] = f.get("unvan") or ""
        ws_f["A8"] = "Təslimatçı:"; ws_f["B8"] = f.get("teslimatci") or ""
        
        for r in range(3, 9):
            ws_f.cell(row=r, column=1).font = font_bold
            ws_f.cell(row=r, column=2).font = font_normal
            
        f_items_headers = ["S/S", "Artikl", "Malın Kodu (Barkod)", "Malın Adı", "Miqdar", "Qiymət", "Faktura %", "Endirimli Qiymət", "Cəm (AZN)"]
        ws_f.row_dimensions[10].height = 24
        for c_idx, h in enumerate(f_items_headers, 1):
            cell = ws_f.cell(row=10, column=c_idx, value=h)
            cell.font = font_header
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border_cell
            
        f_items = faktura_mallari.get(f_no, [])
        item_row = 11
        for s_idx, itm in enumerate(f_items, 1):
            artikl_val = clean_artikl_code(itm.get("real_kod") or itm.get("artikl"))
                
            ws_f.cell(row=item_row, column=1, value=s_idx).alignment = align_center
            ws_f.cell(row=item_row, column=2, value=artikl_val).alignment = align_center
            ws_f.cell(row=item_row, column=3, value=str(itm.get("barkod") or "")).alignment = align_center
            ws_f.cell(row=item_row, column=4, value=itm.get("malin_adi") or "").alignment = align_left
            ws_f.cell(row=item_row, column=5, value=float(itm.get("miqdar") or 0)).alignment = align_right
            ws_f.cell(row=item_row, column=6, value=float(itm.get("qiymet") or 0)).alignment = align_right
            ws_f.cell(row=item_row, column=7, value=float(itm.get("endirim_faiz") or 0)).alignment = align_right
            ws_f.cell(row=item_row, column=8, value=float(itm.get("endirimli_qiymet") or 0)).alignment = align_right
            ws_f.cell(row=item_row, column=9, value=float(itm.get("cem") or 0)).alignment = align_right
            
            for c in range(1, 10):
                cell = ws_f.cell(row=item_row, column=c)
                cell.font = font_normal
                cell.border = border_cell
                if c in [5, 6, 7, 8, 9]:
                    cell.number_format = "#,##0.00"
                    
            if artikl_val == "KOD TAPILMADI":
                cell_art = ws_f.cell(row=item_row, column=2)
                cell_art.font = Font(name="Calibri", size=11, bold=True, color="DC2626")
                cell_art.fill = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
                
            item_row += 1
            
        ws_f.cell(row=item_row, column=4, value="TOPLAM:").alignment = align_right
        ws_f.cell(row=item_row, column=4).font = font_bold
        ws_f.cell(row=item_row, column=5, value=f"=SUM(E11:E{item_row-1})").alignment = align_right
        ws_f.cell(row=item_row, column=5).font = font_bold
        ws_f.cell(row=item_row, column=5).number_format = "#,##0.00"
        ws_f.cell(row=item_row, column=9, value=f"=SUM(I11:I{item_row-1})").alignment = align_right
        ws_f.cell(row=item_row, column=9).font = font_bold
        ws_f.cell(row=item_row, column=9).number_format = "#,##0.00"
        ws_f.cell(row=item_row, column=5).border = border_total
        ws_f.cell(row=item_row, column=9).border = border_total
        
        item_row += 2
        ws_f.cell(row=item_row, column=7, value="Cəmi:").font = font_bold
        ws_f.cell(row=item_row, column=9, value=float(f.get("cemi_qiymet") or 0)).number_format = "#,##0.00"
        ws_f.cell(row=item_row+1, column=7, value="Yekun Endirim:").font = font_bold
        ws_f.cell(row=item_row+1, column=9, value=float(f.get("endirimi") or 0)).number_format = "#,##0.00"
        ws_f.cell(row=item_row+2, column=7, value="Yekun Məbləğ:").font = font_bold
        ws_f.cell(row=item_row+2, column=9, value=float(f.get("yekun_mebleg") or 0)).number_format = "#,##0.00"
        ws_f.cell(row=item_row+2, column=9).font = font_bold
        
        for col in ws_f.columns:
            max_l = max(len(str(cell.value or '')) for cell in col)
            col_let = get_column_letter(col[0].column)
            ws_f.column_dimensions[col_let].width = max(max_l + 4, 14.0)
            
    return wb
