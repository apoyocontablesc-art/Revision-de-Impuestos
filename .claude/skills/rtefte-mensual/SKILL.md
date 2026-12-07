---
name: rtefte-mensual
description: "Proceso mensual completo de retención en la fuente (formulario 350 DIAN) de las empresas del grupo: SUPLEMENTOS PLUSPOWER S.A.S. (NIT 901534511-2) y SUPLEMENTOS DE COLOMBIA S.A.S. - Suplecol (NIT 901343973-1). Calcula el vencimiento, toma los archivos de Siigo desde la carpeta de Drive Retefuente/2026 donde don Elkin los sube cada mes (o de archivos subidos), genera el borrador del 350 y el papel de trabajo, valida contra la contabilidad, nómina, autorretención por factura, persona natural/jurídica y el borrador de la declaración, y redacta el correo para firma del revisor fiscal. Úsala siempre que el usuario hable de retención en la fuente, rtefte, retefuente, formulario 350, autorretención, validar o revisar la declaración mensual de PlusPower o Suplecol, vencimientos DIAN de retención, la carpeta de retefuente de Drive, o cuando suba un balance o auxiliar de Siigo, aunque no nombre la skill."
---

# Retención en la fuente mensual - PlusPower y Suplecol

Flujo de punta a punta para que cada mes la declaración de retención en la fuente salga revisada antes del
vencimiento. El usuario es contador(a); responde en español, en lenguaje contable, con cifras y comprobantes
concretos. Los criterios técnicos y el manejo de cada alerta están en `references/criterios.md`: léelo antes
de interpretar resultados.

Rutas: `SKILL_DIR` = carpeta de esta skill. Los insumos van en `entradas/<empresa>/AAAA-MM/` y los resultados
en `salidas/<empresa>/AAAA-MM/` del directorio de trabajo; tienen información financiera y no se versionan.

## 0. Empresa

| Clave | Razón social | NIT | Vence (día hábil) | Configuración |
|---|---|---|---|---|
| `pluspower` | SUPLEMENTOS PLUSPOWER S.A.S. | 901534511-2 | 7º | `assets/empresas/pluspower.yaml` |
| `suplecol` | SUPLEMENTOS DE COLOMBIA S.A.S. | 901343973-1 | 9º | `assets/empresas/suplecol.yaml` |

Si el usuario no dice la empresa, dedúcela del nombre de los archivos o del NIT del balance; si hay duda,
pregunta. Una empresa nueva = copiar un YAML de `assets/empresas/` y ajustar NIT, cuentas 2365 y grupos de
impuestos de su informe de bases.

## 1. Periodo y vencimiento

```bash
python3 SKILL_DIR/scripts/vencimiento.py --empresa suplecol              # periodo = mes anterior a hoy
python3 SKILL_DIR/scripts/vencimiento.py --empresa pluspower --periodo 2026-11
python3 SKILL_DIR/scripts/vencimiento.py --empresa suplecol --anio 2027  # calendario completo
```

Dile al usuario la fecha exacta y cuántos días hábiles quedan. Si es URGENTE (≤ 2 días) dilo de primero:
la declaración sin pago total no produce efecto legal, y una extemporánea genera sanción.

## 2. Reunir los insumos

Obligatorios (no ejecutes el proceso sin los tres; pide lo que falte, explicando para qué sirve):

1. **Balance de prueba general** del mes: valor de cada retención (2365), autorretención, reteIVA, pagos.
2. **Movimiento auxiliar por cuenta contable**, descargado **después de los ajustes**: retención por empleado,
   detalle por tercero, autorretención factura por factura.
3. **Informe impuestos detallados** de Siigo **con la columna Identificación**: bases reales y NIT para
   distribuir persona natural / jurídica.

Opcionales: borrador PDF del 350 (para comparar casilla a casilla) y base de pagos laborales (casilla 77).

Dónde buscarlos, en este orden:

1. **Drive, carpeta "Retefuente/2026"** (id `1h0ows3riXHN8KZhkMetIYwIHI0XMkmjq`, dentro de "Retefuente"
   `1dyGwhvtKcgvLJsLXOeLYYtf5QDZlrCZp`). Don Elkin sube ahí cada mes, por empresa:
   - `auxiliar impuestos <mes> <año> <empresa>.xlsx` → `--auxiliar` (hoja `Sheet1`, el auxiliar general)
   - `rtefte año <año> <empresa> sas.xlsx` (libro anual) → `--balance` con la hoja `bce <mes>` y `--bases`
     con la hoja `bases <mes>` (los nombres de hoja varían: "bce sepbre 2026", "bases septbre 2026"; lístalas)
   - `DECLARACION RTEFTE <MES> <AÑO> <EMPRESA>.pdf` → `--declaracion`
   Búscalos con el conector de Drive (`'<id carpeta>' in ancestors`) y descárgalos con
   `download_file_content` (se guardan en disco aunque pesen varios MB). Para otro año, busca la carpeta
   del año dentro de "Retefuente". El libro anual trae el balance y las bases de todos los meses, así que
   también sirve para revisar meses anteriores.
2. Archivos subidos a la conversación.
3. Gmail, si hay conector (asunto tipo "declaracion rtefte <mes>/<año> ... para firma rv"). La cuenta
   conectada puede no ser la que recibió el correo: si no aparece, pide reenviarlo o subirlo.

Copia los archivos a `entradas/<empresa>/AAAA-MM/`.

## 3. Ejecutar

```bash
python3 SKILL_DIR/scripts/procesar_rtefte.py --empresa <pluspower|suplecol> --periodo AAAA-MM \
  --balance entradas/<empresa>/AAAA-MM/<libro o balance>.xlsx [--hoja-balance "bce sepbre 2026"] \
  --auxiliar entradas/<empresa>/AAAA-MM/<auxiliar>.xlsx --hoja-auxiliar Sheet1 \
  --bases entradas/<empresa>/AAAA-MM/<libro o bases>.xlsx [--hoja-bases "bases septbre 2026"] \
  [--declaracion entradas/<empresa>/AAAA-MM/<declaracion>.pdf] [--base-salarios N]
```

Requiere `openpyxl`, `pyyaml`, `holidays` y `pdftotext` (poppler). El auxiliar de Suplecol pesa varios MB
y tarda un par de minutos. Produce en `salidas/<empresa>/AAAA-MM/` el papel de trabajo
(.xlsx: Formulario 350, Validaciones, Detalle cuentas, Bases por tercero, Autorretención, Salarios,
Vs declaración) y un informe .md. La configuración (UVT, cuentas 2365 → concepto/tarifa, grupos de impuestos
de Siigo, umbrales) está en `SKILL_DIR/assets/empresas/<empresa>.yaml`.

Si el script avisa de una cuenta 2365 o un grupo "Impuesto: ..." no configurado, agrégalo al YAML con su
concepto y tarifa, vuelve a ejecutar y haz commit del cambio. Cada enero actualiza la UVT.

## 4. Revisar e interpretar

Lee el informe y las alertas con `references/criterios.md` a la mano. Para cada alerta ALTA:
- Explica qué pasó con cifras, cuentas, comprobantes y terceros concretos.
- Di qué debe hacer la contadora para resolverlo y cuál sería el impacto en el total a pagar.
- No repitas como hallazgo algo que el usuario ya confirmó (ver "Lecciones" en criterios.md); en ese caso,
  solo recuerda el soporte pendiente.

Antes de afirmar algo normativo que pueda haber cambiado, verifícalo en normograma.dian.gov.co. Si el usuario
cita una norma o sentencia, búscala y confírmala antes de rebatirla.

Recomienda firmar solo si no quedan alertas ALTA sin resolver o sin justificación escrita.

## 5. Entregar

1. Envía el papel de trabajo (.xlsx) al usuario.
2. Resume en el chat: vencimiento, total del borrador, tabla de diferencias (si hay declaración), alertas
   ALTA en lenguaje contable y la recomendación firmar / no firmar.
3. Redacta el correo de respuesta al hilo "declaracion rtefte <mes>/<año> <empresa> - para firma rv" con la
   plantilla `assets/correo_revisor.md`: un punto numerado por hallazgo, con cifras, y el valor estimado a pagar
   con los ajustes. Entrégalo como texto listo para copiar; si ofreces crear el borrador en Gmail, advierte
   desde qué cuenta quedaría.
4. Cuando lleguen los archivos corregidos, vuelve al paso 3 hasta que solo queden alertas justificadas.

## 6. Seguimiento

Al cerrar el mes, agrega a la sección "Lecciones" de `references/criterios.md` lo confirmado por el usuario
(p. ej. una retención aceptada pese a la alerta) y los pendientes para el mes siguiente, y haz commit. Así el
siguiente mes no se repiten hallazgos ya resueltos y no se olvidan los pendientes.

Existe un recordatorio programado el día 3 de cada mes que dispara este flujo.
