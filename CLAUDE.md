# Instrucciones para Claude

Repositorio de revisión de impuestos de SUPLEMENTOS PLUSPOWER S.A.S. (NIT 901534511-2). Responder en español.

## Proceso mensual de retención en la fuente

Cuando el usuario entregue el balance del mes (y opcionalmente el auxiliar y la declaración):

1. Copiar los archivos a `entradas/AAAA-MM/` (no se versionan).
2. Ejecutar `python3 rtefte/procesar_rtefte.py --periodo AAAA-MM --balance ... [--auxiliar ...] [--declaracion ...] [--base-salarios N]`.
   - Si el balance es el libro anual, pasar `--hoja-balance` con la hoja del mes.
   - Si el usuario no da la base de salarios, preguntarla o advertir que se usó la de la configuración.
3. Enviar al usuario el papel de trabajo (`salidas/AAAA-MM/*.xlsx`) y un resumen de las alertas ALTA
   en lenguaje contable, con la recomendación de firmar o no.
4. Si aparece una cuenta 2365 nueva o cambian tarifas o UVT, actualizar `config/pluspower.yaml` y hacer commit.

## Criterios acordados con el usuario

- La autorretención especial aplica bases mínimas (C.E. Sección Cuarta, 25-sep-2026, exp. 30246),
  medidas **por factura** (sumando sus líneas), no por línea del auxiliar.
- Las casillas se redondean al múltiplo de mil más cercano y los totales se suman con los valores redondeados.
- La retención por salarios debe coincidir con la nómina electrónica (comprobantes `CC-992`); los
  ajustes manuales en 23650501 se reportan para soporte.
- Antes de afirmar algo normativo que pueda estar desactualizado, verificar con fuentes (normograma DIAN).
