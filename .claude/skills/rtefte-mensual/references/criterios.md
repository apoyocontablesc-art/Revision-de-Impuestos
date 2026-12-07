# Criterios técnicos y manejo de alertas

## Contenido
1. Criterios acordados con el usuario
2. Fuentes normativas
3. Qué hacer con cada alerta
4. Lecciones de meses anteriores

## 1. Criterios acordados con el usuario

| Tema | Criterio |
|---|---|
| Valor de cada retención | Balance de prueba: crédito − débito de cada auxiliar de la 2365 del mes (sin la 236595, que son pagos). |
| Bases | Informe impuestos detallados de Siigo. Sin el informe: base = retención ÷ tarifa (menos exacto). |
| Persona natural / jurídica | Siempre desde el detalle por tercero, nunca asumido. NIT de 9 dígitos que empieza por 8 o 9 = PJ; cédula = PN. Sin NIT, por razón social (S.A.S., LTDA, S.A.). PN va en las casillas 77–112 (rentas de trabajo 77/93, honorarios 79/95, comisiones 80/96, servicios 81/97, compras 86/102…). |
| Comisiones | Netas de devoluciones (23652002 resta). |
| Salarios (77/93) | Retención según nómina electrónica (comprobantes CC-992) y certificado 220. Los ajustes manuales en 23650501 se soportan. La base de la 77 la da la nómina; el usuario la digita en la fila "Salarios y pagos laborales" del informe de bases. |
| Autorretención especial (59/68) | 1,2% (actividad 4799, desde julio 2026; mayo-junio 2026 fue 0,55%). Aplican bases mínimas de retención: 10 UVT en ventas ($523.740 en 2026), 2 UVT en servicios. El umbral se mide **por factura** (sumando todas sus líneas en la 4135), no por línea del auxiliar. Intereses (4210) y ajuste al peso (4295) se excluyen. |
| Redondeo | Cada casilla al múltiplo de mil más cercano; los totales (130, 134, 136, 138) se suman con los valores redondeados. La diferencia con la contabilidad es ajuste al peso. |
| Licenciamiento (S BY SIMONA GROUP) | Hoy en honorarios (29/42). Si es licencia de uso de intangible, evaluar regalías (34/47). |
| Vencimiento | Día hábil según el último dígito del NIT (PlusPower 1 → 7º; Suplecol 3 → 9º) del mes siguiente (`scripts/vencimiento.py --empresa`). Sin pago total la declaración no produce efecto legal. |
| Saldos iniciales en la 2365 | El 350 declara el movimiento del mes. Si un auxiliar trae saldo inicial (reclasificación de un mes anterior) y el borrador usa saldo final, se mueve valor entre conceptos: explicar el origen. |

## 2. Fuentes normativas

- Plazos: art. 1.6.1.13.2.33 DUR 1625/2016, modif. Decreto 2229 de 2023 —
  https://normograma.dian.gov.co/dian/compilacion/docs/decreto_2229_2023.htm
- Bases mínimas en autorretención especial: Consejo de Estado, Sección Cuarta, 25-sep-2026, exp. 30246
  (anuló Oficio DIAN 005622/2017 y Concepto 005623/2023) —
  https://normograma.dian.gov.co/dian/compilacion/docs/11001-03-27-000-2025-00065-00(30246)_20260925.htm
- Autorretención especial: arts. 1.2.6.6 a 1.2.6.11 DUR 1625/2016. Bases y tarifas de retención:
  Decreto 572 de 2025 (verificar estado de su proceso de nulidad).

La norma cambia: antes de afirmar una tarifa, base o plazo que pueda estar desactualizado, verificarlo en
el normograma (www.dian.gov.co suele no responder desde la nube; normograma.dian.gov.co sí). Si el usuario
cita una sentencia o norma, buscarla y confirmarla antes de discutirla: en nov-2026 la observación sobre
bases mínimas estaba desactualizada y el usuario tenía razón.

## 3. Qué hacer con cada alerta

| Alerta | Significado | Acción |
|---|---|---|
| Auxiliar ≠ balance en una cuenta | Auxiliar descargado antes de ajustes o reclasificaciones | Pedir el auxiliar actualizado; mientras tanto se declara lo del balance |
| Informe de bases ≠ balance | Retención registrada fuera del módulo de impuestos o con otra tarifa | Ubicar el comprobante y corregir o soportar |
| Personas naturales en un concepto | Terceros con cédula → columnas PN | Confirmar; es normal en documentos soporte (DS) |
| Salarios: asientos que no vienen de nómina | Ajuste manual en 23650501 | Pedir soporte; verificar nómina electrónica y certificado 220 |
| Autorretención recalculada ≠ contabilizada | Umbral mal aplicado (por línea en vez de por factura) | Ajustar 23657501; revisar meses anteriores con el mismo criterio |
| Casilla de la declaración ≠ calculada | Redondeo o digitación | Corregir el borrador |
| Cuenta o grupo de impuestos no configurado | Cuenta/impuesto nuevo en Siigo | Agregarlo a `assets/pluspower.yaml` y commit |
| Pago del mes anterior ≠ saldo inicial 2365 | Declaración anterior sin pago completo | Revisar recibo 490 |
| Base de salarios tomada de la configuración | No llegó la base del mes | Pedirla |

Recomendar **no firmar** mientras haya alertas ALTA sin resolver o sin justificación escrita.

## 4. Lecciones de meses anteriores

Noviembre 2026: el usuario indicó ignorarlo (lo maneja por fuera). No reportarlo como pendiente ni pedir
sus ajustes; las notas siguientes quedan solo como referencia de criterio.

- Nov-2026: Julián Vargas Arango, retención correcta $298.124 (la nómina CC-992-1513 decía $231.989; ajuste
  CC-1-872 por $66.135). Confirmado por el usuario. Verificar que la nómina electrónica refleje $298.124.
- Nov-2026: 33 de 44 facturas que superan 10 UVT tenían varias líneas; autorretención correcta ≈ $366.279 vs
  $130.519 contabilizada. (Referencia de criterio; no hay pendiente.)
- Nov-2026: el informe de bases venía sin la columna Identificación; pedirla siempre.
- Suplecol sep-2026: el borrador declaró honorarios y comisiones por saldo final; 23651501 y 23652001 traían
  ±5.749,92 de saldo inicial (reclasificación de agosto). El total no cambia: es solo la distribución entre
  casillas 29/42 y 30/43.
- Suplecol sep-2026: autorretención calculada por línea con base mínima $524.000 (hoja "auto renta");
  recalculada por factura da ≈ $75,79 millones vs $59,92 millones contabilizados. Fletes con base mínima
  $100.000 (2 UVT son $104.748 en 2026).
- Suplecol: la retención de nómina se registra con comprobantes CC-1 (no CC-992); tiene muchas personas
  naturales en servicios y compras, y reteIVA (2367 → casilla 131).
- Ene-2026: había PN en servicios 1% (documentos soporte) y en compras 2,5% (Olga Cecilia Rivera).
