# -*- coding: utf-8 -*-
# src/loader.py

from __future__ import annotations

import re
from pathlib import Path
import pandas as pd

# ----------------- Yol ve sabitler -----------------

DATA_DIR = Path("data/raw")
OUTPUT_DIR = Path("data/output")
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

TERMINAL_FILE = Path("data/terminal.xlsx")

# Excel sayfa başına satır limiti
EXCEL_MAX_ROWS = 1_048_576

# Ay dosyalarını tanımak için isim anahtar kelimeleri
MONTH_KEYWORDS = [
    "eylul", "eylül",
    "ekim",
    "kasim", "kasım",
]

# ----------------- Yardımcılar -----------------

def normalize_col(c: str) -> str:
    """
    Kolon adlarını normalize eder:
    - strip + lower
    - TR karakterleri ASCII'ye çevirir
    - alfasayısal dışı karakterleri '_' yapar
    """
    c = str(c).strip().lower()
    c = re.sub(r"\s+", " ", c)
    tr_map = {"ç": "c", "ğ": "g", "ı": "i", "ö": "o", "ş": "s", "ü": "u"}
    c = "".join(tr_map.get(ch, ch) for ch in c)
    c = re.sub(r"[^a-z0-9]+", "_", c).strip("_")
    if c == "":
        c = "unnamed"
    return c


def make_unique(names: list[str]) -> list[str]:
    """
    Aynı başlıktan birden fazla varsa benzersiz hale getirir.
    """
    seen: dict[str, int] = {}
    out: list[str] = []
    for n in names:
        s = str(n) if str(n).strip() else "unnamed"
        if s in seen:
            seen[s] += 1
            out.append(f"{s}_{seen[s]-1}")
        else:
            seen[s] = 1
            out.append(s)
    return out


def choose_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    """
    Normalize isimlerle eşanlamlı adaylar arasından eldeki kolonlarda bulunan ilkini döndürür.
    """
    cols = list(df.columns)
    colset = set(cols)
    # 1) Tam eşleşme
    for cand in candidates:
        if cand in colset:
            return cand
    # 2) Yakın eşleşme
    for col in cols:
        for cand in candidates:
            if cand in col or col in cand:
                return col
    return None


def is_time_like_series(s: pd.Series) -> bool:
    """
    Serinin önemli bir kısmı saat formatına benziyor mu?
    """
    pattern = re.compile(r"^\s*\d{1,2}:\d{2}(:\d{2})?\s*(AM|PM|am|pm)?\s*$")
    total = len(s)
    if total == 0:
        return False
    cnt = 0
    for x in s.astype(str).head(200):
        if pattern.match(x or ""):
            cnt += 1
    return (cnt / min(total, 200)) >= 0.6


def _synonyms() -> dict[str, list[str]]:
    """
    Normalize edilmiş başlık eşanlamlıları.
    ÖNEMLİ: Mantıksal tarih/saat öncelikli (gerçek puantaj zamanı)
    Giriş tarihi/saati sistem entegrasyon zamanı olduğu için kullanılmaz.
    """
    return {
        "personel_no": [
            "personal_numbers", "personal_number", "persno", "pers_no",
            "personel_no", "personelno", "pers_nr", "sicil", "sicil_no",
            "personel_numarasi",
        ],
        "tesis": ["plants", "plant", "tesis", "site", "fabrika", "factory", "location"],
        "terminal": ["terminal", "terminal_name", "terminal_adi", "terminaladi", "terminal_bilgisi"],
        "terminal_id": [
            "terminalid", "terminal_id", "terminal_kodu", "terminalcode",
            "uid_terminaluid", "terminal_altgruid_controlleruid",
        ],
        "uid": ["uid", "u_id", "device_uid", "card_uid", "cardid"],
        "durum": ["durum", "status", "state"],
        "iptal_edildi": ["iptal_edildi", "iptal", "cancelled", "canceled", "is_cancelled", "i_ptal_edildi"],
        "tarih": [
            "mantiksal_tarih",  # ÖNCELİKLİ: Gerçek puantaj tarihi
            "logical_date", 
            "tarih", "date", "gun", "gün", "day", "work_date",
        ],
        "giris": [
            "mantiksal_saat",  # ÖNCELİKLİ: Gerçek puantaj saati
            "check_in", "in_time", "entry_time",
            "manifested_in", "first_in",
        ],
        "cikis": [
            "cikis", "cikis_saati", "cikis_saat", "cikis_zamani", "cikis_time",
            "check_out", "out_time", "exit_time",
            "manifested_out", "manifested_last", "manifested_last_out", "last_out",
        ],
    }

# ----------------- Terminal Yükleme ve Filtreleme -----------------

def load_terminal_table() -> pd.DataFrame:
    """
    Terminal tablosunu yükler ve sadece TMACTIV='X' olanları döndürür.
    """
    if not TERMINAL_FILE.exists():
        print(f"⚠️ Terminal dosyası bulunamadı: {TERMINAL_FILE}")
        return pd.DataFrame()
    
    df_term = pd.read_excel(TERMINAL_FILE, engine="openpyxl")
    
    # Sadece puantajda kullanılacaklar
    df_term = df_term[df_term['TMACTIV'] == 'X'].copy()
    
    print(f"✅ Terminal tablosu yüklendi: {len(df_term)} aktif terminal")
    return df_term

# ----------------- Başlık tespiti -----------------

def _row_header_score(values: list[str]) -> float:
    """
    Bir satırı 'başlık' olma ihtimaline göre skorlar.
    """
    header_keywords = {
        "terminal", "terminal_bilgisi", "terminal_id", "uid", "controller",
        "personal_numbers", "personel", "puantaj", "kart", "plants", "tesis",
        "tarih", "mantiksal_tarih", "mantiksal_saat",
        "giris", "giris_saati", "cikis", "cikis_saati",
        "durum", "iptal", "i_ptal_edildi", "status",
    }
    score = 0.0
    alpha_cnt = 0
    for v in values:
        v_str = "" if v is None else str(v)
        n = normalize_col(v_str)
        if n in header_keywords:
            score += 1.0
        if any(k in n for k in ["tarih", "saat", "time", "date"]):
            score += 0.5
        if any(k in n for k in ["terminal", "uid", "controller"]):
            score += 0.5
        if re.search(r"[a-zA-ZğüşöçıİĞÜŞÖÇ]", v_str):
            alpha_cnt += 1
    if len(values) > 0 and (alpha_cnt / len(values)) >= 0.5:
        score += 1.0
    return score


def _detect_header_row(path: Path, sheet_name: str | int = 0, probe_rows: int = 30) -> int | None:
    """
    Olası başlık satırını tahmin eder.
    """
    probe = pd.read_excel(path, engine="openpyxl", sheet_name=sheet_name, header=None, nrows=probe_rows)
    best_idx = None
    best_score = -1.0
    for idx in range(len(probe)):
        values = [str(x) for x in probe.iloc[idx].tolist()]
        score = _row_header_score(values)
        if score > best_score:
            best_score = score
            best_idx = idx
    return best_idx if (best_idx is not None and best_score >= 1.0) else None


def _read_excel_with_header_detection(path: Path) -> pd.DataFrame:
    """
    Header satırını otomatik tespit ederek Excel okur.
    """
    xlsx = pd.ExcelFile(path, engine="openpyxl")
    sheet0 = xlsx.sheet_names[0]

    def all_unnamed(cols: list[str]) -> bool:
        cn = [normalize_col(c) for c in cols]
        return all(c.startswith("unnamed") for c in cn)

    # 1) header=0
    df_try = pd.read_excel(path, engine="openpyxl", sheet_name=sheet0, header=0)
    if not all_unnamed(list(df_try.columns)):
        return df_try

    # 2) header tespit et
    hdr = _detect_header_row(path, sheet_name=sheet0, probe_rows=30)
    if hdr is not None:
        df_try2 = pd.read_excel(path, engine="openpyxl", sheet_name=sheet0, header=hdr)
        if not all_unnamed(list(df_try2.columns)):
            return df_try2

    # 3) fallback
    df_none = pd.read_excel(path, engine="openpyxl", sheet_name=sheet0, header=None)
    best_row = None
    best_score = -1.0
    for idx in range(min(len(df_none), 50)):
        vals = [str(x) for x in df_none.iloc[idx].tolist()]
        sc = _row_header_score(vals)
        if sc > best_score:
            best_score, best_row = sc, idx

    if best_row is not None:
        header_vals = make_unique([str(x) for x in df_none.iloc[best_row].tolist()])
        df_final = df_none[(best_row + 1):].copy()
        df_final.columns = header_vals
        return df_final

    return df_try

# ----------------- Temizlik -----------------

def _basic_clean(df: pd.DataFrame) -> pd.DataFrame:
    """Tamamen boş satır/sütunları temizler."""
    df = df.copy()
    df.dropna(axis=1, how="all", inplace=True)
    df.dropna(axis=0, how="all", inplace=True)
    for c in df.columns:
        if pd.api.types.is_object_dtype(df[c]):
            df[c] = df[c].astype(str).str.strip()
    return df


def standardize_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = [normalize_col(c) for c in df.columns]
    return df


def filter_valid_terminal_rows(df_raw: pd.DataFrame) -> pd.DataFrame:
    """
    Terminal kolonlarına göre filtreleme:
    - A ve B sütunu (0-1 indeks) 0 değilse VE K ve L sütunu (10-11 indeks) doluysa → AT
    - A ve B doluysa, K ve L boşsa → AL
    - A ve B sıfırsa, K ve L doluysa → AL
    
    Excel'deki A, B, K, L sütunları DataFrame'de 0, 1, 10, 11 indekslerine denk gelir.
    """
    df = df_raw.copy()
    
    # Sütun sayısı kontrolü
    if df.shape[1] < 12:
        print("⚠️ Dosyada 12'den az sütun var, filtreleme yapılamıyor.")
        return df
    
    # A, B, K, L sütunlarını al
    col_a = df.iloc[:, 0]  # A sütunu (indeks 0)
    col_b = df.iloc[:, 1]  # B sütunu (indeks 1)
    col_k = df.iloc[:, 10] # K sütunu (indeks 10)
    col_l = df.iloc[:, 11] # L sütunu (indeks 11)
    
    # Koşulları belirle
    def is_filled(val):
        """Hücre dolu mu (sıfır veya boş değil)"""
        if pd.isna(val):
            return False
        if isinstance(val, (int, float)) and val == 0:
            return False
        if isinstance(val, str) and val.strip() == "":
            return False
        return True
    
    ab_filled = col_a.apply(is_filled) | col_b.apply(is_filled)
    kl_filled = col_k.apply(is_filled) | col_l.apply(is_filled)
    
    # Filtreleme mantığı:
    # AT: A/B dolu VE K/L dolu
    # AL: (A/B dolu VE K/L boş) VEYA (A/B boş VE K/L dolu)
    invalid_mask = ab_filled & kl_filled  # Atılacaklar
    
    df_filtered = df[~invalid_mask].copy()
    
    removed_count = len(df) - len(df_filtered)
    if removed_count > 0:
        print(f"🧹 Terminal kolon filtresi: {removed_count} satır atıldı")
    
    return df_filtered

# ----------------- Ana yükleme -----------------

def load_month(file_path: Path, df_terminal: pd.DataFrame) -> pd.DataFrame:
    """
    Tek bir ay dosyasını okur, terminal filtreleme uygular ve yön bilgisi ekler.
    """
    if not file_path.exists():
        raise FileNotFoundError(f"Dosya yok: {file_path}")

    # 1) Oku
    df_raw = _read_excel_with_header_detection(file_path)
    
    # 1.5) *** YENİ: Terminal kolon filtresi ***
    df_raw = filter_valid_terminal_rows(df_raw)
    
    df_raw = _basic_clean(df_raw)
    df = standardize_columns(df_raw)

    print(f"\n📄 {file_path.name} -> Sütunlar (normalize): {list(df.columns)}")

    # 2) Eşleştirme
    syn = _synonyms()
    found: dict[str, str] = {}
    for std, cands in syn.items():
        chosen = choose_col(df, cands)
        if chosen:
            found[std] = chosen

    print(f"🔎 Eşleştirilen alanlar: {found}")

    # 3) Yardımcı fonksiyonlar
    def to_dt(s: pd.Series) -> pd.Series:
        return pd.to_datetime(s, errors="coerce", dayfirst=True)

    def combine_date_time(date_s: pd.Series, time_s: pd.Series) -> pd.Series:
        date_str = date_s.astype(str)
        is_iso = date_str.str.match(r"^\d{4}-\d{2}-\d{2}$").all()
        return pd.to_datetime(
            date_str + " " + time_s.astype(str),
            errors="coerce",
            dayfirst=(not is_iso)
        )

    # 4) Tarih
    if "tarih" in found:
        tcol = found["tarih"]
        dt = to_dt(df[tcol])
        df["tarih"] = dt.dt.date
    else:
        df["tarih"] = pd.NaT

    # 5) Giriş datetime (önce sadece zaman bilgisi)
    if "giris" in found:
        gcol = found["giris"]
        s = df[gcol]
        if is_time_like_series(s) and "tarih" in df.columns:
            df["zaman"] = combine_date_time(pd.Series(df["tarih"]), s)
        else:
            df["zaman"] = to_dt(s)
            if df["zaman"].isna().all() and "tarih" in df.columns and is_time_like_series(s):
                df["zaman"] = combine_date_time(pd.Series(df["tarih"]), s)
    else:
        df["zaman"] = pd.NaT

    # 6) Diğer alanlar
    if "personel_no" in found:
        df["personel_no"] = df[found["personel_no"]].astype("string")
    if "terminal" in found:
        df["terminal_eski"] = df[found["terminal"]]
    if "terminal_id" in found:
        df["terminal_yeni"] = df[found["terminal_id"]].astype("string")
    if "uid" in found:
        df["uid"] = df[found["uid"]].astype("string")
    if "durum" in found:
        df["durum"] = df[found["durum"]]

    # 7) *** TERMINAL FİLTRELEME ve YÖN BİLGİSİ ***
    if not df_terminal.empty:
        print("🔄 Terminal eşleştirme yapılıyor...")
        
        # 4 farklı ID ile eşleştirme dene
        df_matched = None
        
        # Yeni sistem: TERMINALUID
        if "terminal_yeni" in df.columns:
            df_matched = df.merge(
                df_terminal[['TERMINALUID', 'VZBEW']],
                left_on='terminal_yeni',
                right_on='TERMINALUID',
                how='inner'
            )
        
        # Eski sistem: TERMINAL (eğer eşleşme yoksa)
        if df_matched is None or df_matched.empty:
            if "terminal_eski" in df.columns:
                df_matched = df.merge(
                    df_terminal[['TERMINAL', 'VZBEW']],
                    left_on='terminal_eski',
                    right_on='TERMINAL',
                    how='inner'
                )
        
        if df_matched is not None and not df_matched.empty:
            df = df_matched
            print(f"✅ Terminal filtresi uygulandı: {len(df)} satır kaldı")
        else:
            print("⚠️ Hiçbir terminal eşleşmedi! Veri boş olabilir.")
            return pd.DataFrame()
        
    # 7.5) *** DUPLİKE TEMİZLEME: 20 dk içinde aynı yönlü kayıt varsa ilkini al ***
    if "VZBEW" in df.columns and "zaman" in df.columns:
        print("🧹 Duplike temizleme yapılıyor...")
        
        # Personel + tarih + yön bazında sırala
        df = df.sort_values(["personel_no", "tarih", "VZBEW", "zaman"]).reset_index(drop=True)
        
        # Silinecek satırları işaretle
        to_drop = []
        
        for (personel, tarih, yon), group in df.groupby(["personel_no", "tarih", "VZBEW"], dropna=False):
            group = group.sort_values("zaman")
            last_time = None
            
            for idx, row in group.iterrows():
                current_time = row["zaman"]
                
                if pd.isna(current_time):
                    continue
                
                # İlk kayıt
                if last_time is None:
                    last_time = current_time
                    continue
                
                # 20 dk içindeyse sil
                time_diff = (current_time - last_time).total_seconds() / 60.0
                if time_diff <= 20:
                    to_drop.append(idx)
                else:
                    last_time = current_time
        
        # Duplikeleri sil
        if to_drop:
            df = df.drop(to_drop).reset_index(drop=True)
            print(f"✅ {len(to_drop)} duplike kayıt temizlendi")
    
    # 8) Giriş/Çıkış ayır
    if "VZBEW" in df.columns:
        # + = giriş, - = çıkış
        df["giris_dt"] = df.apply(lambda row: row["zaman"] if row.get("VZBEW") == "+" else pd.NaT, axis=1)
        df["cikis_dt"] = df.apply(lambda row: row["zaman"] if row.get("VZBEW") == "-" else pd.NaT, axis=1)
    else:
        df["giris_dt"] = df.get("zaman", pd.NaT)
        df["cikis_dt"] = pd.NaT

    # 9) Gece vardiyası düzeltmesi
    if "giris_dt" in df.columns and "cikis_dt" in df.columns:
        mask = df["giris_dt"].notna() & df["cikis_dt"].notna() & (df["cikis_dt"] < df["giris_dt"])
        df.loc[mask, "cikis_dt"] = df.loc[mask, "cikis_dt"] + pd.Timedelta(days=1)

    # 10) Tarih yoksa türet
    if "tarih" in df.columns and (df["tarih"].isna().all() if hasattr(df["tarih"], "isna") else True):
        if "giris_dt" in df.columns and df["giris_dt"].notna().any():
            df["tarih"] = df["giris_dt"].dt.date
        elif "cikis_dt" in df.columns and df["cikis_dt"].notna().any():
            df["tarih"] = df["cikis_dt"].dt.date

    # 11) Çıkış kolonları
    keep = [
        "personel_no", "tarih", "giris_dt", "cikis_dt", "VZBEW"
    ]
    present = [c for c in keep if c in df.columns]
    df_std = df[present].copy()
    df_std["kaynak_dosya"] = file_path.name

    # 12) Tamamen boş zaman bilgisi olan satırları at
    if {"tarih", "giris_dt", "cikis_dt"}.issubset(df_std.columns):
        mask_all_empty = df_std["tarih"].isna() & df_std["giris_dt"].isna() & df_std["cikis_dt"].isna()
        df_std = df_std.loc[~mask_all_empty].reset_index(drop=True)

    return df_std

# ----------------- Dosya seçici -----------------

def _iter_month_files() -> list[Path]:
    """
    data/raw içindeki ay dosyalarını tarar.
    """
    files: list[Path] = []
    for p in DATA_DIR.glob("*.xls*"):
        if p.suffix.lower() not in (".xlsx", ".xlsm", ".xls"):
            continue
        name = p.stem.lower()
        if "terminal" in name:
            continue
        if any(k in name for k in MONTH_KEYWORDS):
            files.append(p)

    if not files:
        for p in DATA_DIR.glob("*.xls*"):
            if p.suffix.lower() in (".xlsx", ".xlsm", ".xls") and "terminal" not in p.stem.lower():
                files.append(p)

    files.sort(key=lambda x: x.name)
    return files


def load_all_months() -> pd.DataFrame:
    """
    Bulunan ay dosyalarının tamamını okuyup birleştirir.
    """
    # Terminal tablosunu yükle
    df_terminal = load_terminal_table()
    
    month_files = _iter_month_files()
    print("📚 Bulunan ay dosyaları:", [p.name for p in month_files])

    if not month_files:
        raise RuntimeError("data/raw içinde uygun ay dosyası bulunamadı.")

    frames: list[pd.DataFrame] = []
    for f in month_files:
        df = load_month(f, df_terminal)
        if not df.empty:
            frames.append(df)

    if not frames:
        raise RuntimeError("Hiçbir ay dosyasından veri yüklenemedi!")

    return pd.concat(frames, ignore_index=True)