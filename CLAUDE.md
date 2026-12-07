# Instrucciones para Claude

Para cualquier tarea de retención en la fuente usar la skill `rtefte-mensual`
(`.claude/skills/rtefte-mensual/`), que contiene el flujo completo, los scripts y los criterios.

Repositorio de revisión de impuestos de SUPLEMENTOS PLUSPOWER S.A.S. (NIT 901534511-2) y SUPLEMENTOS DE COLOMBIA S.A.S. - Suplecol (NIT 901343973-1). Don Elkin sube cada mes los archivos de retefuente a Drive, carpeta Retefuente/2026. Responder en español.

## Proceso mensual de retención en la fuente

Archivos obligatorios del mes: balance de prueba, movimiento auxiliar (después de ajustes) e Informe
impuestos detallados de Siigo con la columna Identificación (para distribuir PJ/PN). Si falta alguno,
pedirlo antes de ejecutar. La declaración en PDF es opcional.

1. Copiar los archivos a `entradas/AAAA-MM/` (no se versionan).
2. Ejecutar `python3 .claude/skills/rtefte-mensual/scripts/procesar_rtefte.py --periodo AAAA-MM --balance ... --auxiliar ... --bases ... [--declaracion ...] [--base-salarios N]`.
   - Si el balance o las bases vienen en el libro anual, pasar `--hoja-balance` / `--hoja-bases` con la hoja del mes.
   - Si aparece un grupo "Impuesto: ..." nuevo en el informe de bases, agregarlo a `impuestos_siigo` en la configuración.
   - Si el usuario no da la base de salarios, preguntarla o advertir que se usó la de la configuración.
3. Enviar al usuario el papel de trabajo (`salidas/AAAA-MM/*.xlsx`) y un resumen de las alertas ALTA
   en lenguaje contable, con la recomendación de firmar o no.
4. Si aparece una cuenta 2365 nueva o cambian tarifas o UVT, actualizar `.claude/skills/rtefte-mensual/assets/empresas/<empresa>.yaml` y hacer commit.

## Vencimientos

NIT 901534511 → último dígito 1 → vence el **séptimo día hábil** del mes siguiente al periodo
(art. 1.6.1.13.2.33 DUR 1625/2016, modif. Decreto 2229 de 2023). Calcular con festivos de Colombia
(`pip install holidays`). Nov-2026 vence el 10-dic-2026; dic-2026 vence el 13-ene-2027.
La declaración presentada sin pago total no produce efecto legal.

## Criterios acordados con el usuario

- La autorretención especial aplica bases mínimas (C.E. Sección Cuarta, 25-sep-2026, exp. 30246),
  medidas **por factura** (sumando sus líneas), no por línea del auxiliar.
- Las casillas se redondean al múltiplo de mil más cercano y los totales se suman con los valores redondeados.
- La distribución persona natural / jurídica sale siempre del detalle por tercero (informe de bases con NIT,
  o el auxiliar), nunca se asume.
- Nov-2026: la retención de Julián Vargas es 298.124 (confirmado por el usuario); el comprobante de nómina
  CC-992-1513 decía 231.989 y se ajustó con CC-1-872.
- La retención por salarios debe coincidir con la nómina electrónica (comprobantes `CC-992`); los
  ajustes manuales en 23650501 se reportan para soporte.
- Antes de afirmar algo normativo que pueda estar desactualizado, verificar con fuentes (normograma DIAN).
