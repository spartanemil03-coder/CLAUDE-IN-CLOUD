"""Reto Actinver 2026: valuación diaria estimada del portafolio y comparación con las alternativas descartadas.

Precios de cierre de Yahoo Finance (SIC = dólares × tipo de cambio). Es una estimación: la cifra oficial es la de la
plataforma. No incluye dividendos ni, en las alternativas, costos de operar. Escribe resultados/valuacion_diaria.csv.
"""
import csv
import json
import subprocess
from datetime import datetime, timedelta, timezone
from pathlib import Path
from urllib.parse import quote

SALIDA = Path(__file__).resolve().parent.parent / "resultados" / "valuacion_diaria.csv"
COMPRA, FIN = "2026-10-08", "2026-11-13"
TITULOS = {"MU": 25, "INTC": 210, "PINFRA.MX": 108, "GFNORTEO.MX": 157, "BOLSAA.MX": 848}
EFECTIVO_Y_FONDO = 32_724.93 + 105.65      # poder de compra + ACTIGOB (a costo)
ALTERNATIVAS = {
    "Elegido (MU 50, INTC 41, relleno 9)": {"MU": .50, "INTC": .41, "PINFRA.MX": .03, "GFNORTEO.MX": .03, "BOLSAA.MX": .03},
    "Balanceado de 5": {"MU": .283, "LABB.MX": .237, "CEMEXCPO.MX": .227, "GCC.MX": .167, "BABA": .086},
    "Idea original (NVDA + Banorte)": {"NVDA": .30, "GFNORTEO.MX": .20, "GMEXICOB.MX": .20, "MSFT": .15, "GOOGL": .15},
}
INDICES = ["^SOX", "^GSPC", "^MXX"]


def cierres(ticker):
    url = (f"https://query1.finance.yahoo.com/v8/finance/chart/{quote(ticker)}"
           "?period1=1790812800&period2=1795132800&interval=1d")
    txt = subprocess.run(["curl", "-sS", "-m", "30", "-A", "Mozilla/5.0", url], capture_output=True, text=True, check=True).stdout
    r = json.loads(txt)["chart"]["result"][0]
    zona = timezone(timedelta(seconds=r["meta"]["gmtoffset"]))
    return {datetime.fromtimestamp(s, zona).date().isoformat(): c
            for s, c in zip(r["timestamp"], r["indicators"]["quote"][0]["close"]) if c}


def main():
    tickers = sorted(set(TITULOS) | {t for w in ALTERNATIVAS.values() for t in w}) + INDICES + ["USDMXN=X"]
    p = {t: cierres(t) for t in tickers}

    def precio(t, dia):
        return p[t][max(d for d in p[t] if d <= dia)]

    def pesos(t, dia):
        return precio(t, dia) * (1 if t.endswith(".MX") else precio("USDMXN=X", dia))

    filas = [(d, round(sum(n * pesos(t, d) for t, n in TITULOS.items()) + EFECTIVO_Y_FONDO, 2))
             for d in sorted(p["^GSPC"]) if COMPRA <= d <= FIN]
    with open(SALIDA, "w", newline="") as f:
        w = csv.writer(f)
        w.writerow(["fecha", "valuacion_estimada", "variacion"])
        w.writerows((d, v, round(v / 1e6 - 1, 4)) for d, v in filas)
    for d, v in filas:
        print(d, f"{v:12,.0f} {v / 1e6 - 1:+.2%}")
    print("\nResultado por emisora ($):", {t: round(n * (pesos(t, FIN) - pesos(t, COMPRA))) for t, n in TITULOS.items()})
    for nombre, w in ALTERNATIVAS.items():
        print(f"{nombre}: {sum(x * (pesos(t, FIN) / pesos(t, COMPRA) - 1) for t, x in w.items()):+.1%}")
    for t in INDICES:
        print(f"{t}: {precio(t, FIN) / precio(t, COMPRA) - 1:+.1%}")


if __name__ == "__main__":
    main()
