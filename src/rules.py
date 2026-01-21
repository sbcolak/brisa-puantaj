# -*- coding: utf-8 -*-
# src/rules.py

from datetime import time, timedelta

# Üç vardiya tanımı
VARDIYALAR = {
    1: {"start": time(8, 0), "end": time(16, 0)},
    2: {"start": time(16, 0), "end": time(23, 59, 59)},
    3: {"start": time(0, 0), "end": time(8, 0)},
}

# Maksimum mola süresi (20 dk altı sayılmaz)
MAX_MOLA_SURESI = timedelta(minutes=20)

# Fazla mesai hesaplanması için minimum 1 saat şartı
MIN_FAZLA_MESAI = timedelta(hours=1)

def get_vardiya(dt):
    """Datetime saatine göre vardiya belirler."""
    t = dt.time()

    if time(8, 0) <= t < time(16, 0):
        return 1
    elif time(16, 0) <= t <= time(23, 59, 59):
        return 2
    else:
        return 3