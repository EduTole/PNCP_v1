"""Genera datos/PNCP_steady_decreto_app.xlsx (version ligera, ~2 MB) a partir del
Excel completo del modelo (~46 MB). Solo copia las pestanas que usa la app.
Uso:  python preparar_datos.py "ruta/PNCP_steady_decreto.xlsx"
"""
import sys
from pathlib import Path
import pandas as pd

HOJAS = ["leeme", "diccionario", "nacional", "regional", "base_nacional"]

def preparar(origen, destino=Path(__file__).parent / "datos" / "PNCP_steady_decreto_app.xlsx"):
    destino = Path(destino)
    destino.parent.mkdir(parents=True, exist_ok=True)
    xl = pd.ExcelFile(origen)
    with pd.ExcelWriter(destino) as w:
        for h in HOJAS:
            if h in xl.sheet_names:
                xl.parse(h, dtype={"Medida": str}).to_excel(w, sheet_name=h, index=False)
    print("Listo:", destino)

if __name__ == "__main__":
    preparar(sys.argv[1] if len(sys.argv) > 1 else "PNCP_steady_decreto.xlsx")
