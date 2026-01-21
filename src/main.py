# -*- coding: utf-8 -*-
# src/main.py

from pathlib import Path
import math
import pandas as pd
import numpy as np
from datetime import datetime, timedelta, time
from loader import load_all_months, OUTPUT_DIR, EXCEL_MAX_ROWS
from rules import VARDIYALAR, MAX_MOLA_SURESI, MIN_FAZLA_MESAI, get_vardiya

# Varsayılan hedef çalışma süresi (dakika) - Normal vardiya için 8 saat
DEFAULT_TARGET_MINUTES = 8 * 60  # 480 dk

def _coerce_dt(df: pd.DataFrame) -> pd.DataFrame:
    """Tarih/saat kolonlarını güvenle datetime'a çevirir."""
    df = df.copy()
    if "giris_dt" in df.columns:
        df["giris_dt"] = pd.to_datetime(df["giris_dt"], errors="coerce")
    if "cikis_dt" in df.columns:
        df["cikis_dt"] = pd.to_datetime(df["cikis_dt"], errors="coerce")
    if "tarih" in df.columns:
        try:
            df["tarih"] = pd.to_datetime(df["tarih"], errors="coerce").dt.date
        except Exception:
            pass
    return df


def format_dates_dd_mm_yyyy(df: pd.DataFrame) -> pd.DataFrame:
    """
    Tüm tarih kolonlarını YYYY-MM-DD formatına çevirir.
    Bu format evrensel ve Excel'de karışıklık yaratmaz.
    """
    df = df.copy()
    
    for col in df.columns:
        # Tarih benzeri kolonlar
        if col in ['tarih', 'first_in', 'last_out'] or 'date' in col.lower() or 'tarih' in col.lower():
            try:
                # datetime ise string'e çevir
                if pd.api.types.is_datetime64_any_dtype(df[col]):
                    df[col] = pd.to_datetime(df[col], dayfirst=True).dt.strftime('%Y-%m-%d')
                # date object ise önce datetime'a sonra string'e çevir
                else:
                    df[col] = pd.to_datetime(df[col], errors='coerce', dayfirst=True).dt.strftime('%Y-%m-%d')
            except Exception as e:
                print(f"⚠️ {col} kolonu formatlanamadı: {e}")
    
    return df


def match_pairs_for_day(df_day: pd.DataFrame) -> list:
    """
    Bir personelin bir günlük kayıtlarından giriş-çıkış çiftlerini eşleştirir.
    
    VZBEW kolonuna göre:
    + = giriş
    - = çıkış
    
    Mantık:
    1. Giriş ve çıkışları ayır
    2. Kronolojik olarak eşleştir
    3. 20 dk altı çık-gir = mola (sayma)
    """
    df_day = df_day.sort_values("giris_dt" if "giris_dt" in df_day.columns else "cikis_dt")
    
    entries = []  # giriş zamanları
    exits = []    # çıkış zamanları
    
    for _, row in df_day.iterrows():
        if row.get("VZBEW") == "+":
            # Giriş
            if pd.notna(row.get("giris_dt")):
                entries.append(row["giris_dt"])
        elif row.get("VZBEW") == "-":
            # Çıkış
            if pd.notna(row.get("cikis_dt")):
                exits.append(row["cikis_dt"])
    
    # Giriş-çıkış eşleştir
    pairs = []
    i = 0
    j = 0
    
    while i < len(entries) and j < len(exits):
        start = entries[i]
        end = exits[j]
        
        # Çıkış girişten önce ise atla
        if end < start:
            j += 1
            continue
        
        # 20 dk altı = mola, sayma
        duration = end - start
        if duration < MAX_MOLA_SURESI:
            i += 1
            j += 1
            continue
        
        pairs.append((start, end))
        i += 1
        j += 1
    
    return pairs


def compute_daily_summary(df: pd.DataFrame, target_minutes: int = DEFAULT_TARGET_MINUTES) -> pd.DataFrame:
    """
    Kişi-gün bazında özet üret:
      - vardiya: otomatik belirlenen vardiya (1, 2, 3)
      - first_in: günün ilk giriş saati
      - last_out: günün son çıkış saati
      - pair_count: giriş-çıkış çift adedi
      - total_minutes: o gün toplam çalışma süresi (dakika)
      - hareket_kaydi: toplam hareket sayısı
      - fazla_dk: sadece vardiya bitiş + 1 saat toleransı aştıktan sonraki süre
      - eksik_dk: hedef süre ile karşılaştırma
    
    Fazla mesai kuralı:
    - Vardiya bitiş saati + 1 saat tolerans
    - Örnek: Vardiya 1 (08:00-16:00), kişi 17:30'da çıktı
      → 16:00 + 1 saat = 17:00 (tolerans bitiş)
      → Fazla mesai: 17:30 - 17:00 = 30 dk
    """
    if df.empty:
        return df

    work = df.copy()
    work = _coerce_dt(work)

    # Personel veya tarih olmayanlar ayıklansın
    if "personel_no" not in work.columns:
        work["personel_no"] = pd.NA
    if "tarih" not in work.columns:
        if "giris_dt" in work.columns and work["giris_dt"].notna().any():
            work["tarih"] = work["giris_dt"].dt.date
        elif "cikis_dt" in work.columns and work["cikis_dt"].notna().any():
            work["tarih"] = work["cikis_dt"].dt.date
        else:
            return pd.DataFrame([])

    # Gruplama anahtarları
    group_keys = ["personel_no", "tarih"]

    # Günlük hesaplamalar
    results = []
    
    for (personel, gun), df_day in work.groupby(group_keys, dropna=False):
        # Giriş-çıkış eşleştirme
        pairs = match_pairs_for_day(df_day)
        
        # İlk giriş / son çıkış
        giris_kayitlari = df_day[df_day["VZBEW"] == "+"]["giris_dt"].dropna()
        cikis_kayitlari = df_day[df_day["VZBEW"] == "-"]["cikis_dt"].dropna()
        
        first_in = giris_kayitlari.min() if len(giris_kayitlari) > 0 else pd.NaT
        last_out = cikis_kayitlari.max() if len(cikis_kayitlari) > 0 else pd.NaT
        
        # Vardiya belirleme (ilk giriş saatine göre)
        vardiya = None
        if pd.notna(first_in):
            vardiya = get_vardiya(first_in)
        
        # Toplam çalışma süresi
        total_minutes = 0.0
        for start, end in pairs:
            delta = (end - start).total_seconds() / 60.0
            total_minutes += max(delta, 0.0)
        
        # Fazla mesai hesaplama (1 saat tolerans dahil)
        fazla_dk = 0.0
        if vardiya and pd.notna(last_out):
            vardiya_end = VARDIYALAR[vardiya]["end"]
            
            # Vardiya bitiş zamanını datetime'a çevir
            vardiya_end_dt = datetime.combine(last_out.date(), vardiya_end)
            
            # Gece vardiyası için gün geçişi kontrolü
            if vardiya == 3 and last_out.time() < time(8, 0):
                vardiya_end_dt = vardiya_end_dt + timedelta(days=1)
            
            # 1 saat tolerans ekle
            tolerans_bitis = vardiya_end_dt + MIN_FAZLA_MESAI
            
            # Tolerans sonrası çıkış varsa fazla mesai hesapla
            if last_out > tolerans_bitis:
                fazla_dk = (last_out - tolerans_bitis).total_seconds() / 60.0
        
        # Eksik hesapla
        eksik_dk = max(target_minutes - total_minutes, 0.0)
        
        results.append({
            "personel_no": personel,
            "tarih": gun,
            "vardiya": vardiya,
            "first_in": first_in,
            "last_out": last_out,
            "pair_count": len(pairs),
            "total_minutes": round(total_minutes, 2),
            "hareket_kaydi": len(df_day),
            "fazla_dk": round(fazla_dk, 2),
            "eksik_dk": round(eksik_dk, 2),
        })
    
    agg_df = pd.DataFrame(results)
    
    # Sıralama
    sort_cols = [c for c in ["personel_no", "tarih"] if c in agg_df.columns]
    agg_df = agg_df.sort_values(sort_cols).reset_index(drop=True)
    
    return agg_df


def save_excel_chunked_by_month(df: pd.DataFrame):
    """
    Her 'kaynak_dosya' için ayrı Excel dosyası yazar.
    Tarih formatlarını dd-MM-yyyy olarak formatlar.
    """
    # Tarih formatını düzelt (string'e çevir)
    df = format_dates_dd_mm_yyyy(df)
    
    if "kaynak_dosya" not in df.columns:
        out_xlsx = OUTPUT_DIR / "movements_clean.xlsx"
        with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
            total = len(df)
            if total <= EXCEL_MAX_ROWS:
                df.to_excel(w, sheet_name="data", index=False)
            else:
                chunk_size = EXCEL_MAX_ROWS - 1
                n_chunks = math.ceil(total / chunk_size)
                for i in range(n_chunks):
                    s = i * chunk_size
                    e = min((i + 1) * chunk_size, total)
                    df.iloc[s:e].to_excel(w, sheet_name=f"data_{i+1}", index=False)
        print(f"💾 Excel kaydedildi: {out_xlsx}")
        return

    for month_name, dfg in df.groupby("kaynak_dosya", sort=False):
        safe_name = Path(month_name).stem
        out_xlsx = OUTPUT_DIR / f"movements_clean_{safe_name}.xlsx"
        total = len(dfg)
        chunk_size = EXCEL_MAX_ROWS - 1
        n_chunks = math.ceil(total / chunk_size)
        with pd.ExcelWriter(out_xlsx, engine="openpyxl") as w:
            if n_chunks == 1:
                dfg.to_excel(w, sheet_name=safe_name[:31] or "data", index=False)
            else:
                for i in range(n_chunks):
                    s = i * chunk_size
                    e = min((i + 1) * chunk_size, total)
                    dfg.iloc[s:e].to_excel(w, sheet_name=f"{safe_name[:25]}_{i+1}", index=False)
        print(f"💾 Excel kaydedildi: {out_xlsx} (sheet sayısı: {n_chunks})")


def save_daily_summary_outputs(agg_df: pd.DataFrame):
    """
    Günlük özet çıktılarını SADECE CSV formatında kaydeder.
    Tarih formatı: dd-MM-yyyy
    """
    if agg_df.empty:
        print("ℹ️ Günlük özet boş, kayıt yapılmadı.")
        return

    # Tarih formatını düzelt (string'e çevir)
    df_output = format_dates_dd_mm_yyyy(agg_df)
    
    # CSV kaydet
    out_csv = OUTPUT_DIR / "daily_work_summary.csv"
    df_output.to_csv(out_csv, index=False, encoding="utf-8-sig")
    print(f"💾 Günlük özet CSV kaydedildi: {out_csv}")


def run():
    print("📌 Veriler yükleniyor...")
    df = load_all_months()
    print("✅ Toplam kayıt:", len(df))
    print(df.head(10))
    print(df.dtypes)

    # Parquet
    out_parq = OUTPUT_DIR / "movements_clean.parquet"
    try:
        df.to_parquet(out_parq, index=False)
        print(f"💾 Parquet kaydedildi: {out_parq}")
    except Exception as e:
        print(f"ℹ️ Parquet motoru yok veya hata: {e}")

    # Excel - ay bazlı
    save_excel_chunked_by_month(df)

    # Günlük çalışma özeti
    print("🧮 Günlük çalışma özeti hesaplanıyor...")
    daily = compute_daily_summary(df, target_minutes=DEFAULT_TARGET_MINUTES)
    print("✅ Günlük özet satır sayısı:", len(daily))
    print(daily.head(10))
    
    save_daily_summary_outputs(daily)


if __name__ == "__main__":
    run()