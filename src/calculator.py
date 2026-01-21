
import pandas as pd
from datetime import timedelta
from matcher import match_pairs_for_day, group_by_day, calculate_daily_work
from rules import get_vardiya


def calculate_month(df_clean):
    """Temizlenmiş hareketlerden aylık puantaj hesaplar."""

    results = []

    groups = group_by_day(df_clean)

    for (personel, gun), df_day in groups:
        vardiya = get_vardiya(df_day.iloc[0]["zaman"])

        # giriş/çıkış eşleştirme
        pairs = match_pairs_for_day(df_day)

        if len(pairs) == 0:
            results.append({
                "personel": personel,
                "gun": gun,
                "calisma": timedelta(),
                "gec_giris": timedelta(),
                "erken_cikis": timedelta(),
                "fazla_mesai": timedelta(),
                "durum": "Eksik veri"
            })
            continue

        # günlük çalışma hesaplama
        daily = calculate_daily_work(pairs, vardiya)

        results.append({
            "personel": personel,
            "gun": gun,
            "calisma": daily["calisma"],
            "gec_giris": daily["gec_giris"],
            "erken_cikis": daily["erken_cikis"],
            "fazla_mesai": daily["fazla_mesai"],
            "durum": "Ok"
        })

    return pd.DataFrame(results)
