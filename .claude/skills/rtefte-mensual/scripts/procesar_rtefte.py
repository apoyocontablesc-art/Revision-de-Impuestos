#!/usr/bin/env python3
"""Proceso mensual de retención en la fuente (formulario 350).

Entradas:
  --balance     Balance de prueba de Siigo del mes (obligatorio). Fuente de verdad de las
                retenciones (cuenta 2365) y de la autorretención.
  --auxiliar    Movimiento auxiliar por cuenta contable del mes (opcional, recomendado).
                Permite: detalle por tercero, separar PJ/PN, validar salarios y recalcular
                la autorretención factura por factura.
  --declaracion PDF del borrador del formulario 350 (opcional). Se compara casilla a casilla.

Salida (carpeta salidas/<periodo>/):
  - rtefte_<periodo>_papel_trabajo.xlsx
  - rtefte_<periodo>_informe.md
"""
from __future__ import annotations

import argparse
import collections
import datetime as dt
import re
import subprocess
import sys
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import openpyxl
import yaml
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# --------------------------------------------------------------------------------------
# Formulario 350: casillas por concepto -> (base PJ, ret PJ, base PN, ret PN)
# --------------------------------------------------------------------------------------
CASILLAS = {
    "rentas_trabajo": (None, None, 77, 93),
    "pensiones": (None, None, 78, 94),
    "honorarios": (29, 42, 79, 95),
    "comisiones": (30, 43, 80, 96),
    "servicios": (31, 44, 81, 97),
    "rendimientos": (32, 45, 82, 98),
    "arrendamientos": (33, 46, 83, 99),
    "regalias": (34, 47, 84, 100),
    "dividendos": (35, 48, 85, 101),
    "compras": (36, 49, 86, 102),
    "tarjetas": (37, 50, 87, 103),
    "construccion": (38, 51, 88, 104),
    "enajenacion_activos": (None, None, 89, 105),
    "loterias": (39, 52, 90, 106),
    "hidrocarburos": (40, 53, 91, 107),
    "otros": (41, 54, 92, 108),
    "exterior_sin_convenio": (55, 57, 109, 111),
    "exterior_con_convenio": (56, 58, 110, 112),
    "autorretencion_especial": (59, 68, None, None),
    "autorret_ventas": (60, 69, 113, 121),
    "autorret_honorarios": (61, 70, 114, 122),
    "autorret_comisiones": (62, 71, 115, 123),
    "autorret_servicios": (63, 72, 116, 124),
    "autorret_rendimientos": (64, 73, 117, 125),
    "autorret_otros": (67, 76, 120, 128),
}

NOMBRES = {
    "rentas_trabajo": "Rentas de trabajo",
    "pensiones": "Rentas de pensiones",
    "honorarios": "Honorarios",
    "comisiones": "Comisiones",
    "servicios": "Servicios",
    "rendimientos": "Rendimientos financieros e intereses",
    "arrendamientos": "Arrendamientos",
    "regalias": "Regalías y explotación de la propiedad intelectual",
    "dividendos": "Dividendos y participaciones",
    "compras": "Compras",
    "tarjetas": "Transacciones con tarjetas",
    "construccion": "Contratos de construcción",
    "enajenacion_activos": "Enajenación de activos fijos PN",
    "loterias": "Loterías, rifas, apuestas",
    "hidrocarburos": "Hidrocarburos, carbón y minerales",
    "otros": "Otros pagos sujetos a retención",
    "exterior_sin_convenio": "Exterior - países sin convenio",
    "exterior_con_convenio": "Exterior - países con convenio",
    "autorretencion_especial": "Autorretención especial (art. 114-1 E.T.)",
    "autorret_ventas": "Autorretención ventas",
    "autorret_honorarios": "Autorretención honorarios",
    "autorret_comisiones": "Autorretención comisiones",
    "autorret_servicios": "Autorretención servicios",
    "autorret_rendimientos": "Autorretención rendimientos financieros",
    "autorret_otros": "Autorretención otros conceptos",
}

# Concepto por defecto según subcuenta PUC, para cuentas nuevas no configuradas
CONCEPTO_SUBCUENTA = {
    "236505": "rentas_trabajo",
    "236510": "dividendos",
    "236515": "honorarios",
    "236520": "comisiones",
    "236525": "servicios",
    "236530": "arrendamientos",
    "236535": "rendimientos",
    "236540": "compras",
    "236545": "loterias",
    "236550": "otros",
    "236570": "otros",
    "236575": "autorretencion_especial",
}

MESES = ["enero", "febrero", "marzo", "abril", "mayo", "junio", "julio", "agosto",
         "septiembre", "octubre", "noviembre", "diciembre"]

RE_PJ = re.compile(r"\b(S\.?\s?A\.?\s?S\.?|LTDA\.?|S\.?\s?A\.?|E\.?\s?S\.?\s?P\.?|S\.?\s?C\.?\s?A\.?|"
                   r"COOPERATIVA|FUNDACI[OÓ]N|CORPORACI[OÓ]N|BANCO|BANCOLOMBIA|DIAN)\b", re.I)


def redondear_mil(valor: float) -> int:
    """Aproxima al múltiplo de mil más cercano (formularios DIAN)."""
    d = Decimal(str(valor)) / Decimal(1000)
    return int(d.quantize(Decimal(1), rounding=ROUND_HALF_UP)) * 1000


def es_pj(nombre: str | None, nit: str | None = None) -> bool:
    """Persona jurídica: NIT de 9 dígitos que empieza por 8 o 9; sin NIT, por la razón social."""
    digitos = re.sub(r"\D", "", str(nit or "").split("-")[0])
    if digitos:
        return len(digitos) == 9 and digitos[0] in "89"
    return bool(nombre and RE_PJ.search(nombre))


def normalizar(texto: str) -> str:
    return re.sub(r"\s+", " ", str(texto or "")).strip().lower()


def num(v) -> float:
    if v is None or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        return float(str(v).replace(",", ""))
    except ValueError:
        return 0.0


# --------------------------------------------------------------------------------------
# Lectura de archivos de Siigo
# --------------------------------------------------------------------------------------
@dataclass
class CuentaBalance:
    nivel: str
    codigo: str
    nombre: str
    saldo_inicial: float
    debito: float
    credito: float
    saldo_final: float


def _buscar_encabezado(ws, requeridos: list[str], max_filas: int = 30):
    for i, fila in enumerate(ws.iter_rows(min_row=1, max_row=max_filas, values_only=True), start=1):
        textos = [str(c).strip().lower() if c is not None else "" for c in fila]
        if all(any(req in t for t in textos) for req in requeridos):
            return i, textos
    return None, None


def leer_balance(ruta: Path, hoja: str | None = None) -> tuple[dict[str, CuentaBalance], str]:
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    hojas = [wb[hoja]] if hoja else wb.worksheets
    candidatas = []
    for ws in hojas:
        fila, textos = _buscar_encabezado(ws, ["código cuenta", "saldo final"])
        if fila:
            candidatas.append((ws, fila, textos))
    if not candidatas:
        raise SystemExit(f"No encontré un balance de prueba (columnas 'Código cuenta contable' y "
                         f"'Saldo final') en {ruta.name}")
    # Si hay varias (libro anual), se toma la última hoja de balance
    ws, fila, textos = candidatas[-1]
    idx = {k: next(j for j, t in enumerate(textos) if k in t)
           for k in ["nivel", "código cuenta", "nombre cuenta", "saldo inicial",
                     "débito", "crédito", "saldo final"]}
    cuentas = {}
    for r in ws.iter_rows(min_row=fila + 1, values_only=True):
        codigo = r[idx["código cuenta"]]
        if codigo is None:
            continue
        codigo = str(codigo).strip()
        if not codigo.isdigit():
            continue
        cuentas[codigo] = CuentaBalance(
            nivel=str(r[idx["nivel"]] or ""), codigo=codigo, nombre=str(r[idx["nombre cuenta"]] or "").strip(),
            saldo_inicial=num(r[idx["saldo inicial"]]), debito=num(r[idx["débito"]]),
            credito=num(r[idx["crédito"]]), saldo_final=num(r[idx["saldo final"]]))
    return cuentas, ws.title


@dataclass
class LineaAux:
    codigo: str
    cuenta: str
    comprobante: str
    fecha: str
    tercero: str
    debito: float
    credito: float


def leer_auxiliar(ruta: Path, hoja: str | None = None) -> tuple[list[LineaAux], str]:
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    hojas = [wb[hoja]] if hoja else wb.worksheets
    mejor = None
    for ws in hojas:
        fila, textos = _buscar_encabezado(ws, ["código contable", "comprobante", "débito", "crédito"])
        if not fila:
            continue
        idx = {k: next(j for j, t in enumerate(textos) if t.startswith(k))
               for k in ["código contable", "cuenta contable", "comprobante", "fecha", "nombre del tercero",
                         "débito", "crédito"]}
        lineas = []
        for r in ws.iter_rows(min_row=fila + 1, values_only=True):
            codigo = str(r[idx["código contable"]] or "").strip()
            if not codigo.isdigit():
                continue
            lineas.append(LineaAux(codigo=codigo, cuenta=str(r[idx["cuenta contable"]] or "").strip(),
                                   comprobante=str(r[idx["comprobante"]] or "").strip(),
                                   fecha=str(r[idx["fecha"]] or ""), tercero=str(r[idx["nombre del tercero"]] or "").strip(),
                                   debito=num(r[idx["débito"]]), credito=num(r[idx["crédito"]])))
        # Se prefiere la hoja con más cuentas distintas (el auxiliar general)
        cobertura = len({l.codigo[:4] for l in lineas})
        if mejor is None or cobertura > mejor[0]:
            mejor = (cobertura, lineas, ws.title)
    if not mejor:
        raise SystemExit(f"No encontré un movimiento auxiliar en {ruta.name}")
    return mejor[1], mejor[2]


@dataclass
class LineaBase:
    impuesto: str      # nombre del grupo en Siigo, ej. "Retefuente 11% Comisiones"
    comprobante: str
    nit: str
    tercero: str
    fecha: str
    base: float        # base neta (base - base devolución)
    retencion: float   # retención neta (impuesto - impuesto devolución)


def leer_bases(ruta: Path, hoja: str | None = None) -> tuple[list[LineaBase], float | None, bool, str]:
    """Lee el 'Informe impuestos detallados' de Siigo.

    Devuelve (líneas, base_salarios_manual, tiene_nit, hoja). La base de salarios se toma de la
    fila 'Salarios y pagos laborales' si el usuario la agregó al informe (como en el libro anual).
    """
    wb = openpyxl.load_workbook(ruta, data_only=True, read_only=True)
    hojas = [wb[hoja]] if hoja else wb.worksheets
    candidatas = []
    for ws in hojas:
        fila, textos = _buscar_encabezado(ws, ["comprobante", "nombre tercero", "base compras"])
        if fila:
            candidatas.append((ws, fila, textos))
    if not candidatas:
        raise SystemExit(f"No encontré el 'Informe impuestos detallados' (columnas Comprobante, Nombre tercero, "
                         f"Base compras) en {ruta.name}")
    ws, fila, textos = candidatas[-1]

    def col(prefijo):
        return next((j for j, t in enumerate(textos) if t.startswith(prefijo)), None)

    i_comp, i_nit, i_ter, i_fec = col("comprobante"), col("identificaci"), col("nombre tercero"), col("fecha")
    i_base, i_imp = col("base compras"), col("valor impuesto compras")
    i_bdev, i_idev = col("base devolución"), col("valor impuesto devolución")
    lineas, grupo, base_sal = [], None, None
    for r in ws.iter_rows(min_row=fila + 1, values_only=True):
        primera = str(r[i_comp] or "").strip()
        if primera.lower().startswith("impuesto:"):
            grupo = re.sub(r"\s+", " ", primera.split(":", 1)[1]).strip()
            continue
        if any(isinstance(c, str) and "total rentas laborales" in c.lower() for c in r):
            numeros = [num(c) for c in r if isinstance(c, (int, float))]
            base_sal = numeros[0] if numeros else base_sal
            continue
        if primera.lower().startswith("salarios y pagos"):
            # Fila digitada a mano: no siempre respeta las columnas; la base es el primer número
            numeros = [num(c) for c in r[1:] if isinstance(c, (int, float))]
            base_sal = numeros[0] if numeros else None
            continue
        if primera.lower().startswith(("tipo:", "procesado")) or not primera or grupo is None:
            continue
        if not re.match(r"^[A-Z]{1,4}-\d", primera):
            continue
        lineas.append(LineaBase(
            impuesto=grupo, comprobante=primera,
            nit=str(r[i_nit] or "").strip() if i_nit is not None else "",
            tercero=str(r[i_ter] or "").strip(), fecha=str(r[i_fec] or ""),
            base=num(r[i_base]) - (num(r[i_bdev]) if i_bdev is not None else 0),
            retencion=num(r[i_imp]) - (num(r[i_idev]) if i_idev is not None else 0)))
    return lineas, base_sal, i_nit is not None, ws.title


def leer_declaracion_pdf(ruta: Path) -> dict[int, int]:
    """Extrae (casilla -> valor) del PDF del formulario 350 (mejor esfuerzo)."""
    try:
        texto = subprocess.run(["pdftotext", "-layout", str(ruta), "-"], capture_output=True,
                               text=True, check=True).stdout
    except (FileNotFoundError, subprocess.CalledProcessError) as e:
        print(f"Aviso: no pude leer el PDF de la declaración ({e})", file=sys.stderr)
        return {}
    validas = set(range(29, 139))
    valores: dict[int, int] = {}
    for linea in texto.splitlines():
        for m in re.finditer(r"(?<![\d,.])(\d{2,3})\s{2,}([\d][\d,.]*)(?![\d,.])", linea):
            casilla, valor = int(m.group(1)), m.group(2)
            if casilla in validas and casilla not in valores:
                valores[casilla] = int(valor.replace(",", "").replace(".", ""))
    return valores


# --------------------------------------------------------------------------------------
# Cálculo
# --------------------------------------------------------------------------------------
@dataclass
class Renglon:
    cuenta: str
    nombre: str
    concepto: str
    tipo: str          # PJ / PN
    tarifa: float | None
    retencion: float
    base: float | None
    fuente_base: str


@dataclass
class Resultado:
    periodo: str
    renglones: list[Renglon] = field(default_factory=list)
    alertas: list[tuple[str, str]] = field(default_factory=list)  # (nivel, texto)
    autorret_facturas: list[tuple] = field(default_factory=list)
    salarios: list[tuple] = field(default_factory=list)
    formulario: dict[int, int] = field(default_factory=dict)
    cuadre: dict = field(default_factory=dict)
    comparacion: list[tuple] = field(default_factory=list)
    bases_detalle: list[tuple] = field(default_factory=list)

    def alerta(self, nivel: str, texto: str):
        self.alertas.append((nivel, texto))


def procesar(cfg: dict, balance: dict[str, CuentaBalance], aux: list[LineaAux] | None,
             periodo: str, base_salarios: float | None, declaracion: dict[int, int] | None,
             bases: list[LineaBase] | None = None, base_salarios_informe: float | None = None) -> Resultado:
    res = Resultado(periodo=periodo)
    anio = int(periodo[:4])
    uvt = cfg["uvt"].get(anio)
    if not uvt:
        res.alerta("ALTA", f"No hay UVT configurada para {anio} en el archivo de configuración.")
        uvt = 0
    tol = cfg.get("tolerancia", 1000)
    mapeo = {str(k): v for k, v in cfg["cuentas_2365"].items()}
    excluidas = tuple(cfg.get("cuentas_excluidas", []))

    aux_por_cuenta: dict[str, list[LineaAux]] = collections.defaultdict(list)
    if aux:
        for l in aux:
            aux_por_cuenta[l.codigo].append(l)

    # ---- 1. Retenciones de la 2365 desde el balance (fuente de verdad del valor) -----
    movs = []  # (codigo, nombre, concepto, tarifa, tipo_defecto, movimiento)
    for codigo, c in sorted(balance.items()):
        if not (codigo.startswith("2365") and len(codigo) == 8) or codigo.startswith(excluidas):
            continue
        mov = c.credito - c.debito
        if abs(mov) < 0.005:
            continue
        conf = mapeo.get(codigo)
        if conf is None:
            concepto = CONCEPTO_SUBCUENTA.get(codigo[:6], "otros")
            m = re.search(r"(\d+(?:[.,]\d+)?)\s*%", c.nombre)
            tarifa = float(m.group(1).replace(",", ".")) / 100 if m else None
            conf = {"concepto": concepto, "tarifa": tarifa, "tipo": "PJ"}
            res.alerta("ALTA", f"Cuenta {codigo} '{c.nombre}' no está configurada: se asumió concepto "
                               f"'{concepto}', tarifa {tarifa}. Agréguela a config/*.yaml.")
        movs.append((codigo, c.nombre, conf["concepto"], conf.get("tarifa"), conf.get("tipo", "PJ"), mov))

    # Saldos iniciales en auxiliares de retención: reclasificaciones de meses anteriores que el
    # borrador puede estar declarando por saldo final en lugar de por movimiento del mes.
    arrastres = [(k, c) for k, c in sorted(balance.items())
                 if k.startswith("2365") and len(k) == 8 and not k.startswith(excluidas) and abs(c.saldo_inicial) > 0.5]
    if arrastres:
        detalle = "; ".join(f"{k} {c.nombre} saldo inicial {c.saldo_inicial:,.2f}" for k, c in arrastres)
        res.alerta("MEDIA", f"Auxiliares de la 2365 con saldo inicial (arrastre de meses anteriores): {detalle}. "
                            f"El proceso declara el movimiento del mes; si el borrador usa el saldo final, la "
                            f"diferencia entre conceptos viene de aquí. Verificar el origen de la reclasificación.")
        res.cuadre["arrastres_2365"] = sum(c.saldo_inicial for _, c in arrastres)

    especiales = ("rentas_trabajo", "autorretencion_especial")

    # ---- 1a. Distribución PJ/PN y bases desde el informe de bases (si se entregó) ---
    cubiertos: set[str] = set()
    if bases:
        mapa_imp = {normalizar(k): v for k, v in cfg.get("impuestos_siigo", {}).items()}
        por_concepto: dict[str, list[LineaBase]] = collections.defaultdict(list)
        for lb in bases:
            concepto = mapa_imp.get(normalizar(lb.impuesto))
            if concepto == "ignorar":
                continue
            if concepto is None:
                if abs(lb.retencion) > 0.005:
                    res.alerta("ALTA", f"Informe de bases: el impuesto '{lb.impuesto}' no está en "
                                       f"'impuestos_siigo' de la configuración ({lb.comprobante}, {lb.tercero}). "
                                       f"Agréguelo para saber a qué renglón del 350 corresponde.")
                continue
            por_concepto[concepto].append(lb)
            res.bases_detalle.append((lb.impuesto, NOMBRES.get(concepto, concepto), lb.comprobante, lb.fecha,
                                      lb.nit, lb.tercero, "PJ" if es_pj(lb.tercero, lb.nit) else "PN",
                                      lb.base, lb.retencion))
        conceptos_bal = collections.defaultdict(list)
        for m in movs:
            if m[2] not in especiales:
                conceptos_bal[m[2]].append(m)
        for concepto in sorted(set(conceptos_bal) | set(por_concepto)):
            lineas = por_concepto.get(concepto, [])
            cuentas = conceptos_bal.get(concepto, [])
            ret_bal = sum(m[5] for m in cuentas)
            if not lineas:
                continue  # se resuelve con el auxiliar (1b)
            cubiertos.add(concepto)
            porti = collections.defaultdict(lambda: [0.0, 0.0])
            for lb in lineas:
                t = "PJ" if es_pj(lb.tercero, lb.nit) else "PN"
                porti[t][0] += lb.base
                porti[t][1] += lb.retencion
            ret_inf = sum(v[1] for v in porti.values())
            if abs(ret_inf - ret_bal) > tol:
                res.alerta("ALTA", f"{NOMBRES.get(concepto, concepto)}: el informe de bases suma retención "
                                   f"{ret_inf:,.0f} y el balance {ret_bal:,.0f} (dif. {ret_bal - ret_inf:,.0f}). "
                                   f"Se declara la retención del balance repartida en la proporción PJ/PN del "
                                   f"informe; revise la base.")
            if porti.get("PN") and abs(porti["PN"][1]) > 0.005:
                nombres = sorted({lb.tercero for lb in lineas if not es_pj(lb.tercero, lb.nit)})
                res.alerta("MEDIA", f"{NOMBRES.get(concepto, concepto)}: personas naturales (columna PN del 350): "
                                    f"{', '.join(nombres)}.")
            for t, (b, r) in sorted(porti.items()):
                if abs(r) < 0.005 and abs(b) < 0.005:
                    continue
                ret = ret_bal * (r / ret_inf) if ret_inf else 0.0
                res.renglones.append(Renglon(", ".join(m[0] for m in cuentas) or "(sin cuenta)",
                                             "Informe impuestos detallados", concepto, t,
                                             (r / b) if b else None, ret, b, "informe de bases (Siigo)"))

    # ---- 1b. Cuentas no cubiertas por el informe: PJ/PN con el auxiliar --------------
    for codigo, nombre, concepto, tarifa, tipo, mov in movs:
        if concepto in cubiertos:
            continue
        partes: dict[str, float] = {tipo: mov}
        lineas = aux_por_cuenta.get(codigo, [])
        if concepto not in especiales:
            if not lineas:
                res.alerta("ALTA", f"Cuenta {codigo} '{nombre}': no hay detalle por tercero en el auxiliar ni en el "
                                   f"informe de bases; se asumió todo como {tipo}.")
            else:
                pn = sum(l.credito - l.debito for l in lineas if not es_pj(l.tercero))
                partes = {"PN": pn, "PJ": mov - pn}
                mov_aux = sum(l.credito - l.debito for l in lineas)
                if abs(mov_aux - mov) > 1:
                    res.alerta("ALTA", f"Cuenta {codigo} '{nombre}': el auxiliar suma {mov_aux:,.2f} y el balance "
                                       f"{mov:,.2f} (dif. {mov - mov_aux:,.2f}). El auxiliar no está actualizado o "
                                       f"hay reclasificaciones; la diferencia se asignó a persona jurídica.")
                if abs(pn) > 0.005:
                    nombres = sorted({l.tercero for l in lineas if not es_pj(l.tercero)})
                    res.alerta("MEDIA", f"Cuenta {codigo}: personas naturales (columna PN del 350): "
                                        f"{', '.join(nombres)}. Clasificado por nombre; entregue el informe de "
                                        f"bases con NIT para mayor precisión.")
        for t, valor in partes.items():
            if abs(valor) < 0.005:
                continue
            if tarifa:
                base, fuente = valor / tarifa, f"retención / {tarifa:.2%}"
            else:
                base, fuente = None, "pendiente"
            res.renglones.append(Renglon(codigo, nombre, concepto, t, tarifa, valor, base, fuente))

    # ---- 2. Salarios ----------------------------------------------------------------
    sal = [r for r in res.renglones if r.concepto == "rentas_trabajo"]
    if sal:
        if base_salarios is not None:
            base, fuente = base_salarios, "--base-salarios"
        elif base_salarios_informe:
            base, fuente = base_salarios_informe, "informe de bases (fila 'Salarios y pagos laborales')"
        else:
            base, fuente = cfg.get("salarios", {}).get("base_por_defecto"), "config (base_por_defecto)"
            res.alerta("MEDIA", f"Base de salarios (casilla 77) tomada de la configuración: {base:,.0f}. "
                                f"Confírmela con la nómina del mes o pásela con --base-salarios.")
        total_ret = sum(r.retencion for r in sal)
        for r in sal:
            r.base = base * (r.retencion / total_ret) if base and total_ret else None
            r.fuente_base = fuente
        prefijo = cfg.get("salarios", {}).get("prefijo_comprobante_nomina", "")
        if aux:
            for codigo in {r.cuenta for r in sal}:
                lineas = aux_por_cuenta.get(codigo, [])
                for l in lineas:
                    origen = "nómina" if l.comprobante.startswith(prefijo) else "AJUSTE MANUAL"
                    res.salarios.append((l.tercero, l.comprobante, l.fecha, l.credito - l.debito, origen))
                mov_aux = sum(l.credito - l.debito for l in lineas)
                mov_bal = balance[codigo].credito - balance[codigo].debito
                ajustes = [l for l in lineas if not l.comprobante.startswith(prefijo)]
                if ajustes:
                    res.alerta("ALTA", f"Salarios {codigo}: hay asientos que no vienen de nómina "
                                       f"({', '.join(l.comprobante for l in ajustes)}). Soportar el ajuste.")
                if abs(mov_aux - mov_bal) > 1:
                    res.alerta("ALTA", f"Salarios {codigo}: la nómina en el auxiliar suma {mov_aux:,.0f} y el "
                                       f"balance {mov_bal:,.0f} (dif. {mov_bal - mov_aux:,.0f}). Confirmar con la "
                                       f"nómina electrónica cuál es la retención real por empleado.")

    # ---- 3. Autorretención especial: recálculo factura por factura ------------------
    ar_cfg = cfg.get("autorretencion", {})
    ar_bal = [r for r in res.renglones if r.concepto == "autorretencion_especial"]
    ar_contable = sum(r.retencion for r in ar_bal)
    if aux and ar_cfg:
        tarifa = ar_cfg["tarifa"]
        cuentas_ing = {str(k): v for k, v in ar_cfg["cuentas_ingreso"].items()}
        devol = tuple(str(x) for x in ar_cfg.get("devoluciones", []))
        facturas: dict[tuple[str, str], dict] = {}
        base_total = 0.0
        for l in aux:
            pref = next((p for p in cuentas_ing if l.codigo.startswith(p)), None)
            if pref is None and not l.codigo.startswith(devol):
                continue
            clave = (pref or "devol", l.comprobante)
            f = facturas.setdefault(clave, {"tercero": l.tercero, "fecha": l.fecha, "valor": 0.0, "lineas": 0})
            f["valor"] += l.credito - l.debito
            f["lineas"] += 1
        for (pref, comp), f in sorted(facturas.items()):
            if pref == "devol":
                if abs(f["valor"]) > 0.005:
                    res.alerta("MEDIA", f"Devolución en ventas {comp} por {f['valor']:,.0f}: revisar si "
                                        f"afecta la base de autorretención.")
                continue
            umbral = cuentas_ing[pref]["umbral_uvt"] * uvt
            if f["valor"] >= umbral:
                base_total += f["valor"]
                res.autorret_facturas.append((comp, f["fecha"], f["tercero"], pref, f["lineas"], f["valor"],
                                              f["valor"] * tarifa))
        calculada = base_total * tarifa
        res.cuadre["autorret_base_recalculada"] = base_total
        res.cuadre["autorret_recalculada"] = calculada
        res.cuadre["autorret_contable"] = ar_contable
        n_partidas = sum(1 for x in res.autorret_facturas if x[4] > 1)
        if abs(calculada - ar_contable) > tol:
            res.alerta("ALTA", f"Autorretención: recalculada por factura = {calculada:,.0f} (base "
                               f"{base_total:,.0f}, {len(res.autorret_facturas)} facturas ≥ umbral, "
                               f"{n_partidas} de ellas con varias líneas) vs contabilizada {ar_contable:,.0f}. "
                               f"Diferencia {calculada - ar_contable:,.0f}. El umbral se mide por factura, no por línea.")
        # El formulario refleja lo contabilizado (base = autorretención / tarifa); el recálculo
        # queda en la hoja "Autorretención" y como alerta para corregir el asiento si aplica.
    elif ar_bal:
        res.alerta("MEDIA", "Autorretención sin auxiliar de ingresos: la base se calculó como "
                            "autorretención / tarifa y no se verificaron los umbrales por factura.")

    # ---- 4. Retención de IVA --------------------------------------------------------
    reteiva = 0.0
    for codigo, c in balance.items():
        if len(codigo) == 8 and codigo.startswith(tuple(cfg.get("cuentas_reteiva", []))):
            reteiva += c.credito - c.debito

    # ---- 5. Formulario 350 ----------------------------------------------------------
    acum: dict[int, float] = collections.defaultdict(float)
    for r in res.renglones:
        cas = CASILLAS.get(r.concepto)
        if not cas:
            res.alerta("ALTA", f"Concepto desconocido '{r.concepto}' en cuenta {r.cuenta}.")
            continue
        bpj, rpj, bpn, rpn = cas
        cb, cr = (bpj, rpj) if r.tipo == "PJ" else (bpn, rpn)
        if cb is None:
            cb, cr = (bpn, rpn) if r.tipo == "PJ" else (bpj, rpj)
        acum[cr] += r.retencion
        if r.base is not None:
            acum[cb] += r.base
        else:
            res.alerta("ALTA", f"Falta la base de la cuenta {r.cuenta} (casilla {cb}).")
    form = {k: redondear_mil(v) for k, v in acum.items()}
    casillas_ret = [c[i] for c in CASILLAS.values() for i in (1, 3) if c[i] is not None]
    form[129] = 0
    form[130] = sum(form.get(c, 0) for c in casillas_ret) - form[129]
    form[131] = redondear_mil(reteiva)
    form[132] = 0
    form[133] = 0
    form[134] = form[131] + form[132] - form[133]
    form[135] = 0
    form[136] = form[130] + form[134] + form[135]
    form[137] = 0
    form[138] = form[136] + form[137]
    res.formulario = dict(sorted(form.items()))

    # ---- 6. Cuadre con la contabilidad ---------------------------------------------
    total_contable = sum(r.retencion for r in res.renglones) + reteiva
    res.cuadre["total_contable_2365"] = total_contable
    res.cuadre["total_formulario"] = form[136]
    res.cuadre["ajuste_al_peso"] = form[136] - total_contable
    sin_redondeo = round(sum(acum.get(c, 0) for c in casillas_ret) + reteiva)
    if abs(form[136] - total_contable) > 1000 * max(1, len([c for c in casillas_ret if acum.get(c)])) / 2:
        res.alerta("ALTA", f"Total formulario {form[136]:,.0f} vs contabilidad {total_contable:,.0f}: diferencia "
                           f"mayor a la esperada por redondeo.")
    pagos = sum(c.debito for k, c in balance.items() if k.startswith(excluidas) and len(k) == 8)
    saldo_ini = balance.get("2365").saldo_inicial if "2365" in balance else None
    res.cuadre["saldo_inicial_2365"] = saldo_ini
    res.cuadre["pagos_dian_mes"] = pagos
    if saldo_ini is not None and abs(abs(saldo_ini) - pagos) > 1:
        res.alerta("MEDIA", f"Pago a la DIAN del mes ({pagos:,.0f}) distinto del saldo inicial de la 2365 "
                            f"({abs(saldo_ini):,.0f}): verificar que la declaración anterior quedó pagada completa.")
    res.cuadre["sin_redondeo"] = sin_redondeo

    # ---- 7. Comparación con el borrador de la declaración ---------------------------
    if declaracion:
        todas = sorted(set(res.formulario) | {k for k, v in declaracion.items() if v})
        for c in todas:
            calc, decl = res.formulario.get(c, 0), declaracion.get(c, 0)
            res.comparacion.append((c, calc, decl, decl - calc))
            if calc != decl:
                res.alerta("ALTA", f"Casilla {c}: declaración {decl:,.0f} vs calculado {calc:,.0f} "
                                   f"(dif. {decl - calc:,.0f}).")
    return res


# --------------------------------------------------------------------------------------
# Salidas
# --------------------------------------------------------------------------------------
def nombre_casilla(c: int) -> str:
    for concepto, cas in CASILLAS.items():
        if c in cas:
            i = cas.index(c)
            return f"{NOMBRES[concepto]} - {'base' if i % 2 == 0 else 'retención'} {'PJ' if i < 2 else 'PN'}"
    return {129: "Menos retenciones en exceso o indebidas", 130: "Total retenciones renta",
            131: "ReteIVA a responsables de IVA", 132: "ReteIVA servicios no residentes",
            133: "Menos reteIVA en exceso", 134: "Total retenciones IVA", 135: "Retención timbre",
            136: "Total retenciones", 137: "Sanciones", 138: "Total retenciones más sanciones"}.get(c, "")


def escribir_excel(res: Resultado, cfg: dict, ruta: Path):
    wb = openpyxl.Workbook()
    negrita = Font(bold=True)
    relleno = PatternFill("solid", fgColor="DDEBF7")
    alerta_fill = {"ALTA": PatternFill("solid", fgColor="F8CBAD"), "MEDIA": PatternFill("solid", fgColor="FFF2CC")}
    fmt = "#,##0;-#,##0"

    def encabezado(ws, titulo, cols):
        emp = cfg["empresa"]
        ws.append([titulo])
        ws.append([f"{emp['razon_social']}  NIT {emp['nit']}-{emp['dv']}  -  Periodo {res.periodo}"])
        ws.append([])
        ws.append(cols)
        for c in ws[4]:
            c.font, c.fill = negrita, relleno
        ws["A1"].font = Font(bold=True, size=13)

    def anchos(ws, w):
        for i, x in enumerate(w, 1):
            ws.column_dimensions[get_column_letter(i)].width = x

    # Formulario
    ws = wb.active
    ws.title = "Formulario 350"
    encabezado(ws, "Borrador formulario 350 - Retención en la fuente", ["Casilla", "Descripción", "Valor"])
    for c, v in res.formulario.items():
        if v or c >= 129:
            ws.append([c, nombre_casilla(c), v])
            ws.cell(ws.max_row, 3).number_format = fmt
            if c in (130, 136, 138):
                for cell in ws[ws.max_row]:
                    cell.font = negrita
    anchos(ws, [9, 60, 16])

    # Detalle por cuenta
    ws = wb.create_sheet("Detalle cuentas")
    encabezado(ws, "Detalle por cuenta (balance)", ["Cuenta", "Nombre", "Concepto", "Tipo", "Tarifa",
                                                    "Retención", "Base", "Fuente base", "Base redondeada",
                                                    "Retención redondeada"])
    for r in res.renglones:
        ws.append([r.cuenta, r.nombre, NOMBRES.get(r.concepto, r.concepto), r.tipo, r.tarifa, r.retencion,
                   r.base, r.fuente_base, redondear_mil(r.base) if r.base is not None else None,
                   redondear_mil(r.retencion)])
        ws.cell(ws.max_row, 5).number_format = "0.00%"
        for col in (6, 7, 9, 10):
            ws.cell(ws.max_row, col).number_format = "#,##0.00"
    fila_tot = ws.max_row + 1
    ws.cell(fila_tot, 1, "TOTAL").font = negrita
    ws.cell(fila_tot, 6, f"=SUM(F5:F{fila_tot - 1})").number_format = "#,##0.00"
    anchos(ws, [11, 34, 34, 6, 8, 15, 16, 30, 16, 16])

    # Autorretención
    if res.autorret_facturas or "autorret_recalculada" in res.cuadre:
        ws = wb.create_sheet("Autorretención")
        encabezado(ws, "Autorretención especial - facturas que superan el umbral",
                   ["Factura", "Fecha", "Tercero", "Cuenta", "Líneas en auxiliar", "Ingreso", "Autorretención"])
        for f in res.autorret_facturas:
            ws.append(list(f))
            ws.cell(ws.max_row, 6).number_format = "#,##0.00"
            ws.cell(ws.max_row, 7).number_format = "#,##0.00"
        n = ws.max_row
        ws.append(["TOTAL", None, None, None, None, f"=SUM(F5:F{n})", f"=SUM(G5:G{n})"])
        ws.append(["Contabilizado (balance)", None, None, None, None, None, res.cuadre.get("autorret_contable")])
        for row in ws.iter_rows(min_row=n + 1, max_row=ws.max_row):
            row[0].font = negrita
            row[5].number_format = row[6].number_format = "#,##0.00"
        anchos(ws, [14, 12, 30, 8, 10, 16, 16])

    # Bases por tercero
    if res.bases_detalle:
        ws = wb.create_sheet("Bases por tercero")
        encabezado(ws, "Informe impuestos detallados - clasificación PJ/PN",
                   ["Impuesto Siigo", "Concepto 350", "Comprobante", "Fecha", "Identificación", "Tercero",
                    "Tipo", "Base neta", "Retención neta"])
        for b in res.bases_detalle:
            ws.append(list(b))
            ws.cell(ws.max_row, 8).number_format = ws.cell(ws.max_row, 9).number_format = "#,##0.00"
            if b[6] == "PN":
                for cell in ws[ws.max_row]:
                    cell.fill = alerta_fill["MEDIA"]
        anchos(ws, [30, 26, 13, 12, 14, 34, 6, 15, 14])

    # Salarios
    if res.salarios:
        ws = wb.create_sheet("Salarios")
        encabezado(ws, "Retención por salarios (auxiliar 23650501)",
                   ["Empleado", "Comprobante", "Fecha", "Retención", "Origen"])
        for s in res.salarios:
            ws.append(list(s))
            ws.cell(ws.max_row, 4).number_format = fmt
            if s[4] != "nómina":
                for cell in ws[ws.max_row]:
                    cell.fill = alerta_fill["ALTA"]
        anchos(ws, [36, 16, 12, 14, 16])

    # Comparación con la declaración
    if res.comparacion:
        ws = wb.create_sheet("Vs declaración")
        encabezado(ws, "Comparación con el borrador de la declaración",
                   ["Casilla", "Descripción", "Calculado", "Declarado", "Diferencia"])
        for c, calc, decl, dif in res.comparacion:
            ws.append([c, nombre_casilla(c), calc, decl, dif])
            for col in (3, 4, 5):
                ws.cell(ws.max_row, col).number_format = fmt
            if dif:
                for cell in ws[ws.max_row]:
                    cell.fill = alerta_fill["ALTA"]
        anchos(ws, [9, 60, 15, 15, 13])

    # Validaciones
    ws = wb.create_sheet("Validaciones", 1)
    encabezado(ws, "Validaciones y alertas", ["Nivel", "Detalle"])
    for nivel, texto in sorted(res.alertas, key=lambda a: a[0] != "ALTA"):
        ws.append([nivel, texto])
        ws.cell(ws.max_row, 1).fill = alerta_fill.get(nivel, relleno)
        ws.cell(ws.max_row, 2).alignment = Alignment(wrap_text=True, vertical="top")
    if not res.alertas:
        ws.append(["OK", "Sin alertas."])
    ws.append([])
    ws.append(["Cuadre", ""])
    ws.cell(ws.max_row, 1).font = negrita
    for k, v in res.cuadre.items():
        ws.append([k, v])
        ws.cell(ws.max_row, 2).number_format = "#,##0.00"
    anchos(ws, [28, 120])
    wb.save(ruta)


def escribir_informe(res: Resultado, cfg: dict, ruta: Path, entradas: dict):
    emp = cfg["empresa"]
    anio, mes = int(res.periodo[:4]), int(res.periodo[5:7])
    L = [f"# Retención en la fuente {MESES[mes - 1]} {anio} - {emp['razon_social']}", "",
         f"Generado: {dt.datetime.now():%Y-%m-%d %H:%M}", ""]
    for k, v in entradas.items():
        if v:
            L.append(f"- {k}: `{v}`")
    L += ["", "## Borrador formulario 350", "", "| Casilla | Descripción | Valor |", "|---:|---|---:|"]
    for c, v in res.formulario.items():
        if v or c in (130, 136, 138):
            L.append(f"| {c} | {nombre_casilla(c)} | {v:,.0f} |")
    L += ["", "## Cuadre", ""]
    for k, v in res.cuadre.items():
        L.append(f"- {k}: {v:,.2f}" if isinstance(v, (int, float)) else f"- {k}: {v}")
    if res.comparacion:
        difs = [x for x in res.comparacion if x[3]]
        L += ["", "## Comparación con la declaración", ""]
        if not difs:
            L.append("Todas las casillas coinciden.")
        else:
            L += ["| Casilla | Calculado | Declarado | Diferencia |", "|---:|---:|---:|---:|"]
            L += [f"| {c} | {a:,.0f} | {b:,.0f} | {d:,.0f} |" for c, a, b, d in difs]
    L += ["", "## Alertas", ""]
    if not res.alertas:
        L.append("Sin alertas.")
    for nivel, texto in sorted(res.alertas, key=lambda a: a[0] != "ALTA"):
        L.append(f"- **{nivel}**: {texto}")
    ruta.write_text("\n".join(L) + "\n", encoding="utf-8")
    return "\n".join(L)


def main():
    p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    p.add_argument("--balance", required=True, type=Path)
    p.add_argument("--hoja-balance")
    p.add_argument("--auxiliar", required=True, type=Path,
                   help="Movimiento auxiliar por cuenta contable del mes (obligatorio)")
    p.add_argument("--hoja-auxiliar")
    p.add_argument("--bases", type=Path,
                   help="Informe impuestos detallados de Siigo (bases por tercero, idealmente con Identificación)")
    p.add_argument("--hoja-bases")
    p.add_argument("--declaracion", type=Path, help="PDF del borrador del formulario 350")
    p.add_argument("--periodo", required=True, help="AAAA-MM, ej. 2026-11")
    p.add_argument("--base-salarios", type=float, help="Base de pagos laborales (casilla 77)")
    p.add_argument("--empresa", default="pluspower",
                   help="Clave de la empresa: archivo assets/empresas/<empresa>.yaml (pluspower, suplecol, ...)")
    p.add_argument("--config", type=Path, help="Ruta explícita de configuración (anula --empresa)")
    p.add_argument("--salida", type=Path, default=Path.cwd() / "salidas",
                   help="Carpeta de resultados; se guarda en <salida>/<empresa>/<periodo>")
    a = p.parse_args()
    if not re.fullmatch(r"\d{4}-\d{2}", a.periodo):
        raise SystemExit("--periodo debe tener formato AAAA-MM")

    if a.config is None:
        a.config = Path(__file__).resolve().parent.parent / "assets" / "empresas" / f"{a.empresa}.yaml"
        if not a.config.exists():
            disponibles = sorted(x.stem for x in a.config.parent.glob("*.yaml"))
            raise SystemExit(f"No existe la empresa '{a.empresa}'. Disponibles: {', '.join(disponibles)}")
    cfg = yaml.safe_load(a.config.read_text(encoding="utf-8"))
    clave = cfg["empresa"].get("clave", a.empresa)
    balance, hoja_b = leer_balance(a.balance, a.hoja_balance)
    aux, hoja_a = leer_auxiliar(a.auxiliar, a.hoja_auxiliar)
    bases, base_sal_inf, tiene_nit, hoja_bs = (leer_bases(a.bases, a.hoja_bases) if a.bases
                                               else (None, None, False, None))
    decl = leer_declaracion_pdf(a.declaracion) if a.declaracion else None

    res = procesar(cfg, balance, aux, a.periodo, a.base_salarios, decl, bases, base_sal_inf)
    if a.bases and not tiene_nit:
        res.alerta("MEDIA", "El informe de bases no trae la columna 'Identificación': la clasificación PJ/PN se "
                            "hizo por la razón social. Descárguelo de Siigo con la identificación del tercero.")
    if not a.bases:
        res.alerta("MEDIA", "No se entregó el informe de bases (Informe impuestos detallados): las bases se "
                            "calcularon como retención / tarifa y la clasificación PJ/PN salió del auxiliar.")
    carpeta = a.salida / clave / a.periodo
    carpeta.mkdir(parents=True, exist_ok=True)
    xlsx = carpeta / f"rtefte_{clave}_{a.periodo}_papel_trabajo.xlsx"
    md = carpeta / f"rtefte_{clave}_{a.periodo}_informe.md"
    escribir_excel(res, cfg, xlsx)
    texto = escribir_informe(res, cfg, md, {
        "Balance": f"{a.balance.name} [{hoja_b}]",
        "Auxiliar": f"{a.auxiliar.name} [{hoja_a}]",
        "Informe de bases": f"{a.bases.name} [{hoja_bs}]" if a.bases else None,
        "Declaración": a.declaracion.name if a.declaracion else None})
    print(texto)
    print(f"\nArchivos: {xlsx}\n          {md}")


if __name__ == "__main__":
    main()
