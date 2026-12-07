#!/usr/bin/env python3
"""Fecha de vencimiento de la retención en la fuente (formulario 350).

Regla: art. 1.6.1.13.2.33 DUR 1625/2016, modificado por el Decreto 2229 de 2023 (2024 en adelante).
El plazo es el día hábil N del mes siguiente al periodo, según el último dígito del NIT (sin DV):
1→7º, 2→8º, 3→9º, 4→10º, 5→11º, 6→12º, 7→13º, 8→14º, 9→15º, 0→16º.
El periodo de diciembre vence en enero del año siguiente.

Uso:  python3 vencimiento.py --empresa suplecol --periodo 2026-11 [--hoy 2026-12-07] [--anio 2027]
"""
import argparse
import datetime as dt
import subprocess
import sys

try:
    import holidays
except ImportError:  # instala la librería de festivos si no está
    subprocess.run([sys.executable, "-m", "pip", "install", "-q", "holidays"], check=True)
    import holidays

DIA_HABIL = {1: 7, 2: 8, 3: 9, 4: 10, 5: 11, 6: 12, 7: 13, 8: 14, 9: 15, 0: 16}
DIAS = ["lunes", "martes", "miércoles", "jueves", "viernes", "sábado", "domingo"]
MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]


def habil_n(anio: int, mes: int, n: int, festivos) -> dt.date:
    d, c = dt.date(anio, mes, 1), 0
    while True:
        if d.weekday() < 5 and d not in festivos:
            c += 1
            if c == n:
                return d
        d += dt.timedelta(days=1)


def vencimiento(periodo: str, nit: str) -> dt.date:
    anio, mes = map(int, periodo.split("-"))
    anio_v, mes_v = (anio + 1, 1) if mes == 12 else (anio, mes + 1)
    digito = int(str(nit).split("-")[0].strip()[-1])
    festivos = holidays.Colombia(years=[anio_v])
    return habil_n(anio_v, mes_v, DIA_HABIL[digito], festivos)


def dias_habiles_entre(desde: dt.date, hasta: dt.date) -> int:
    festivos = holidays.Colombia(years=range(desde.year, hasta.year + 1))
    n, d = 0, desde + dt.timedelta(days=1)
    while d <= hasta:
        if d.weekday() < 5 and d not in festivos:
            n += 1
        d += dt.timedelta(days=1)
    return n


def main():
    a = argparse.ArgumentParser()
    a.add_argument("--periodo", help="AAAA-MM del periodo a declarar")
    a.add_argument("--anio", type=int, help="Imprime el calendario de los 12 periodos de ese año")
    a.add_argument("--empresa", help="Clave de assets/empresas/<empresa>.yaml; toma el NIT de ahí")
    a.add_argument("--nit", default="901534511")
    a.add_argument("--hoy", help="AAAA-MM-DD (por defecto hoy)")
    x = a.parse_args()
    hoy = dt.date.fromisoformat(x.hoy) if x.hoy else dt.date.today()
    if x.empresa:
        import pathlib, re
        cfg = (pathlib.Path(__file__).resolve().parent.parent / "assets" / "empresas" / f"{x.empresa}.yaml").read_text()
        x.nit = re.search(r'nit:\s*"?(\d+)', cfg).group(1)
    if x.anio:
        for m in range(1, 13):
            v = vencimiento(f"{x.anio}-{m:02d}", x.nit)
            print(f"{MESES[m-1].capitalize()} {x.anio}: {DIAS[v.weekday()]} {v:%d/%m/%Y}")
        return
    periodo = x.periodo or (f"{hoy.year - 1}-12" if hoy.month == 1 else f"{hoy.year}-{hoy.month - 1:02d}")
    v = vencimiento(periodo, x.nit)
    restan = dias_habiles_entre(hoy, v) if v >= hoy else -dias_habiles_entre(v, hoy)
    print(f"periodo={periodo}")
    print(f"vence={v.isoformat()} ({DIAS[v.weekday()]} {v.day} de {MESES[v.month-1]} de {v.year})")
    print(f"dias_habiles_restantes={restan}")
    if restan < 0:
        print("ESTADO=VENCIDA: presentar con sanción por extemporaneidad (art. 641 E.T.).")
    elif restan <= 2:
        print("ESTADO=URGENTE")


if __name__ == "__main__":
    main()
