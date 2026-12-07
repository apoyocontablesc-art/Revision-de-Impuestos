---
name: rtefte-mensual
description: "Proceso mensual completo de retención en la fuente (formulario 350 DIAN) de SUPLEMENTOS PLUSPOWER S.A.S. (NIT 901534511-2): calcula el vencimiento, pide y recibe los informes de Siigo (balance de prueba, auxiliar, informe impuestos detallados), genera el borrador del 350 y el papel de trabajo, valida contra la contabilidad, nómina, autorretención por factura y el borrador de la declaración, y redacta el correo 'para firma rv' al revisor fiscal. Úsala siempre que el usuario hable de la retención en la fuente, rtefte, retefuente, formulario 350, autorretención, la declaración mensual de PlusPower, revisar una declaración 'para firma', vencimientos DIAN de retención, o cuando suba un balance/auxiliar de Siigo de PlusPower, aunque no nombre la skill."
---

# Retención en la fuente mensual - PlusPower

Flujo de punta a punta para que cada mes la declaración de retención en la fuente salga revisada antes del
vencimiento. El usuario es contador(a); responde en español, en lenguaje contable, con cifras y comprobantes
concretos. Los criterios técnicos y el manejo de cada alerta están en `references/criterios.md`: léelo antes
de interpretar resultados.

Rutas: `SKILL_DIR` = carpeta de esta skill. Los insumos van en `entradas/AAAA-MM/` y los resultados en
`salidas/AAAA-MM/` del directorio de trabajo; ambas carpetas tienen información financiera y no se versionan.

## 1. Periodo y vencimiento

```bash
python3 SKILL_DIR/scripts/vencimiento.py              # periodo = mes anterior a hoy
python3 SKILL_DIR/scripts/vencimiento.py --periodo 2026-11
python3 SKILL_DIR/scripts/vencimiento.py --anio 2027  # calendario completo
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

Dónde buscarlos: archivos subidos a la conversación; o en Gmail si hay conector (busca p. ej.
`rtefte OR "declaracion rtefte" newer:...` con adjuntos). La conexión de Gmail puede no ser la cuenta donde
llegó el correo (ha pasado con canolaerika@gmail.com): si no aparece, pide reenviarlo o subir los archivos.
Copia los archivos a `entradas/AAAA-MM/`. Si vienen en el libro anual (`rtefte_año_AAAA_pluspower.xlsx`,
una hoja "bce <mes>" y otra "bases <mes>"), usa esas hojas.

## 3. Ejecutar

```bash
python3 SKILL_DIR/scripts/procesar_rtefte.py --periodo AAAA-MM \
  --balance entradas/AAAA-MM/<balance>.xlsx [--hoja-balance "bce novbre 2026"] \
  --auxiliar entradas/AAAA-MM/<auxiliar>.xlsx \
  --bases entradas/AAAA-MM/<bases>.xlsx [--hoja-bases "bases novbre 2026"] \
  [--declaracion entradas/AAAA-MM/<declaracion>.pdf] [--base-salarios N]
```

Requiere `openpyxl`, `pyyaml` y `pdftotext` (poppler). Produce en `salidas/AAAA-MM/` el papel de trabajo
(.xlsx: Formulario 350, Validaciones, Detalle cuentas, Bases por tercero, Autorretención, Salarios,
Vs declaración) y un informe .md. La configuración (UVT, cuentas 2365 → concepto/tarifa, grupos de impuestos
de Siigo, umbrales) está en `SKILL_DIR/assets/pluspower.yaml`.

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
3. Redacta el correo de respuesta al hilo "declaracion rtefte <mes>/<año> pluspower - para firma rv" con la
   plantilla `assets/correo_revisor.md`: un punto numerado por hallazgo, con cifras, y el valor estimado a pagar
   con los ajustes. Entrégalo como texto listo para copiar; si ofreces crear el borrador en Gmail, advierte
   desde qué cuenta quedaría.
4. Cuando lleguen los archivos corregidos, vuelve al paso 3 hasta que solo queden alertas justificadas.

## 6. Seguimiento

Al cerrar el mes, agrega a la sección "Lecciones" de `references/criterios.md` lo confirmado por el usuario
(p. ej. una retención aceptada pese a la alerta) y los pendientes para el mes siguiente, y haz commit. Así el
siguiente mes no se repiten hallazgos ya resueltos y no se olvidan los pendientes.

Existe un recordatorio programado el día 3 de cada mes que dispara este flujo.
