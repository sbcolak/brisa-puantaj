
import pandas as pd

def clean_movements(df_mov, df_terminal):
    # Gereksiz kolonları temizle
    keep_cols = [
        "Personel numarası",
        "Puantaj kart no.",
        "Datetime",
        "UID TerminalUID"
    ]
    df = df_mov[keep_cols].copy()

    # Terminal yönünü bağla
    df = df.merge(
        df_terminal,
        how="left",
        left_on="UID TerminalUID",
        right_on="TERMINALUID"
    )

    # Yön bilgisi olmayanları at
    df = df.dropna(subset=["VZBEW"])

    # okunabilir kolonlar
    df = df.rename(columns={
        "Personel numarası": "personel",
        "Puantaj kart no.": "kart",
        "Datetime": "zaman",
        "VZBEW": "yon"
    })

    df = df.sort_values(by=["personel", "zaman"])
    return df
