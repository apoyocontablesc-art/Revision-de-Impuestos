# Revisión de impuestos - Retención en la fuente mensual (formulario 350)

Proceso automático para elaborar y revisar la declaración de retención en la fuente de
**SUPLEMENTOS PLUSPOWER S.A.S.** a partir de los informes de Siigo.

## Qué necesito cada mes

| Archivo (de Siigo) | ¿Obligatorio? | Para qué sirve |
|---|---|---|
| **Balance de prueba general** del mes (xlsx) | **Sí** | Retenciones de la 2365, autorretención, reteIVA, pagos a la DIAN. Es la fuente de verdad del valor retenido. |
| **Movimiento auxiliar por cuenta contable** del mes (xlsx), generado después de los ajustes | **Sí** | Detalle por tercero para distribuir entre persona jurídica y natural, revisión de salarios contra nómina y recálculo de la autorretención **factura por factura**. |
| **Informe impuestos detallados** (bases), **con la columna Identificación** | **Sí** (muy recomendado) | Base real de cada factura y NIT del tercero: con el NIT la clasificación PJ/PN es exacta (NIT de 9 dígitos que empieza por 8 o 9 = jurídica; cédula = natural). Si se agrega la fila manual "Salarios y pagos laborales", de ahí se toma la base de la casilla 77. |
| Borrador de la **declaración** (PDF del 350) | Opcional | Comparación casilla por casilla contra lo calculado. |
| Base de pagos laborales (casilla 77) | Opcional | Prioridad: `--base-salarios`, luego la fila de salarios del informe de bases, luego la configuración. |

El proceso **no corre sin el auxiliar**. Sin el informe de bases funciona, pero calcula las bases como
retención / tarifa y clasifica PJ/PN por la razón social (avisa con una alerta).

## Cómo se ejecuta

```bash
python3 .claude/skills/rtefte-mensual/scripts/procesar_rtefte.py --periodo 2026-12 \
  --balance entradas/2026-12/balance.xlsx \
  --auxiliar entradas/2026-12/auxiliar.xlsx \
  --bases entradas/2026-12/impuestos_detallados.xlsx \
  --declaracion entradas/2026-12/declaracion.pdf \
  --base-salarios 12394000
```

Si el balance está dentro del libro anual (una hoja por mes), indique la hoja con
`--hoja-balance "bce dic 2026"` (y para el informe de bases, `--hoja-bases "bases dic 2026"`).

Resultados en `salidas/<periodo>/`:

- `rtefte_<periodo>_papel_trabajo.xlsx`: hojas *Formulario 350*, *Validaciones*, *Detalle cuentas*,
  *Autorretención*, *Salarios* y *Vs declaración*.
- `rtefte_<periodo>_informe.md`: resumen con casillas, cuadre y alertas.

## Qué valida

1. **Cuadre con la 2365**: total del formulario frente al movimiento del mes, con la diferencia por redondeo.
2. **Redondeo DIAN**: cada casilla se aproxima al múltiplo de mil más cercano y los totales se suman con los valores redondeados.
3. **Auxiliar frente a balance** por cuenta: detecta auxiliares desactualizados o reclasificaciones.
4. **Salarios**: retención por empleado según nómina (comprobantes `CC-992`) frente a balance, y marca los ajustes manuales.
5. **Autorretención especial**: aplica las bases mínimas (Sentencia del Consejo de Estado del 25-sep-2026, exp. 30246) **sumando todas las líneas de cada factura** antes de comparar con el umbral (10 UVT en ventas).
6. **Persona jurídica / natural**: por NIT con el informe de bases; si no hay NIT, por razón social (S.A.S, LTDA, S.A., …). Las personas naturales van a las casillas 79-108 del 350.
   Además compara la retención del informe de bases con la del balance por concepto.
7. **Pago del mes anterior**: compara el pago a la DIAN (236595) con el saldo inicial de la 2365.
8. **Declaración**: diferencias casilla por casilla.

## Configuración

`.claude/skills/rtefte-mensual/assets/empresas/<empresa>.yaml` contiene el NIT, la UVT de cada año, el mapeo de cuentas auxiliares de
la 2365 a conceptos y tarifas, los umbrales de autorretención y el prefijo de los comprobantes de nómina.
**Cada enero** actualice la UVT. **Cuando se cree una cuenta nueva** en la 2365, agréguela al mapeo
(el proceso avisa si encuentra una cuenta sin configurar).

## Privacidad

Las carpetas `entradas/` y `salidas/` contienen información financiera y **no se suben al
repositorio** (están en `.gitignore`).
