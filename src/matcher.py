
import pandas as pd
from datetime import timedelta
from rules import VARDIYALAR, MAX_MOLA_SURESI, MIN_FAZLA_MESAI, get_vardiya

def group_by_day(df):
    """Personel için günlere göre hareketleri ayırır."""
    df["gun"] = df["zaman"].dt.date
    return df.groupby(["personel", "gun"])


def match_pairs_for_day(df_day):
    """Bir gün içindeki giriş/çıkışları eşleştirir."""
    df_day = df_day.sort_values("zaman")
    entries = []
    exits = []

    for _, row in df_day.iterrows():
        if row["yon"] == "+":      # giriş
            entries.append(row["zaman"])
        elif row["yon"] == "-":    # çıkış
            exits.append(row["zaman"])

    pairs = []
    i = 0
    j = 0

    while i < len(entries) and j < len(exits):
        start = entries[i]
        end = exits[j]

        # 20 dk altı çık-gir = mola → sayma
        if end - start < MAX_MOLA_SURESI:
            i += 1
            j += 1
            continue

        pairs.append((start, end))
        i += 1
        j += 1

    return pairs


def calculate_daily_work(pairs, vardiya):
    """Vardiya kurallarına göre günlük çalışma, eksik, fazla hesaplar."""

    vardiya_start = VARDIYALAR[vardiya]["start"]
    vardiya_end   = VARDIYALAR[vardiya]["end"]

    # Vardiya zamanlarını datetime'a çevir
    st0 = pairs[0][0].replace(hour=vardiya_start.hour, minute=vardiya_start.minute)
    en0 = pairs[0][0].replace(hour=vardiya_end.hour, minute=vardiya_end.minute)

    total = timedelta()

    for start, end in pairs:
        total += (end - start)

    # geç giriş
    gec_giris = timedelta()
    if pairs[0][0] > st0:
        gec_giris = pairs[0][0] - st0

    # erken çıkış
    erken_cikis = timedelta()
    if pairs[-1][1] < en0:
        erken_cikis = en0 - pairs[-1][1]

    # fazla mesai
    fazla = timedelta()
    if pairs[-1][1] > en0:
        fazla = pairs[-1][1] - en0
        if fazla < MIN_FAZLA_MESAI:
            fazla = timedelta()    # 1 saatten azsa sayma

    return {
        "calisma": total,
        "gec_giris": gec_giris,
        "erken_cikis": erken_cikis,
        "fazla_mesai": fazla
    }
