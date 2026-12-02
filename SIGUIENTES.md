# Lo que sigue

Las plantillas que siguen, en orden de prioridad: primero lo que más se busca y ya tiene fuente, después lo que espera
una publicación oficial. Cada una entra con su script en `generar/`, sus casos en `pruebas/` y su fundamento leído en la
Biblioteca fiscal de Cumplida a la fecha del hecho. Nada se teclea de memoria: si la fuente no está, la plantilla espera.

| # | Plantilla | Qué haría | Fuente que necesita | Estado de la fuente |
| --- | --- | --- | --- | --- |
| 1 | **Calendario fiscal 2027** (`.xlsx` y archivo de calendario `.ics`) | Los vencimientos de 2027 por obligación y por régimen, prorrogados al día hábil, para importar a Google Calendar u Outlook. | Regla 2.1.6 de la RMF para 2027 (días inhábiles y vacaciones del SAT); los artículos del día 17 ya leídos para la cartera (LISR 14, 106, 113-E, 116; LIVA 5-D y 32, fr. VIII); LISR 76 y 150 para la anual. | La RMF para 2027 se publica en el DOF a fines de diciembre de 2026: generar en cuanto esté en la biblioteca y en `dias-habiles-fiscales`. Es lo más buscado en diciembre y enero. |
| 2 | **Pago provisional de personas morales** | Coeficiente de utilidad, ingresos nominales, PTU pagada, pérdidas por amortizar actualizadas y pago a cargo del mes (LISR 14). | LISR 14 y 9 (tasa); CFF 17-A e INPC para actualizar pérdidas (ya están en este repositorio). | Disponible: se puede construir ya. |
| 3 | **Aguinaldo y PTU** | Aguinaldo proporcional y su parte exenta; reparto de la PTU por días y por salarios. | LFT 87 y 117 a 131; LISR 93 (exentos en UMA) y 9 (renta gravable para la PTU); valor de la UMA vigente (DOF del INEGI); para la retención, la tarifa del artículo 96 (Anexo 8 de la RMF). | La tarifa del Anexo 8 y la UMA ya están en datos-fiscales-mx; el aguinaldo, la PTU y su ISR ya se calculan en línea en calculadoras-de-nomina-mx. Falta la plantilla y el reparto de la PTU (LFT 117 a 131). |
| 4 | **Depreciación fiscal** | Hecha en la versión 1.2.0 (`papel-de-trabajo-depreciacion-fiscal.xlsx`), junto con la anual de personas morales y físicas, el ajuste anual por inflación y la calculadora de honorarios. | LISR 31 a 36 leídos en la biblioteca el 1 de diciembre de 2026 (texto vigente al 31 de diciembre de 2026). | Publicada. Para 2027 cambian los montos del artículo 36 y entran los artículos 78-A a 78-E: hacer la versión 2027 cuando la biblioteca tenga esos textos aprobados. |
| 8 | **Anuales del ejercicio 2027** | Las mismas plantillas de la versión 1.2.0 con las reglas de 2027 (límites de los artículos 78-A a 78-E, montos nuevos del artículo 36, tabla del RESICO reformada). | Reforma publicada en el DOF del 13 de noviembre de 2026; Anexo 8 de la RMF para 2027 (tarifa anual). | La biblioteca no tiene todavía el texto de los artículos 78-A a 78-E; esperar el texto aprobado y la tarifa de 2027. |
| 9 | **Lo que la versión 1.2.0 no calcula** | Utilidad distribuida por reducción de capital (LISR 78, fr. I y II), ISR de dividendos que no vienen de la CUFIN (LISR 10), UFIN negativa de ejercicios anteriores, ganancia por enajenación de activos, arrastre de la pérdida por intereses de personas físicas. | LISR 10, 22 y 78 completos; RLISR para la cancelación del ajuste anual. | Leer en la biblioteca antes de construir; son secciones que se agregan a las plantillas existentes. |
| 5 | **Conciliación de CFDI contra contabilidad** | Pegar el reporte de CFDI emitidos y recibidos (descarga del SAT) y la balanza o el auxiliar, y ver qué no cuadra por RFC y por mes. | No requiere disposición: es aritmética de cruce. Opcional: catálogos del Anexo 20 para tipo de comprobante y método de pago. | Disponible. Es justo lo que Cumplida hace sola cada día: buena entrada al producto. |
| 6 | **Checklist de cierre anual** | Lista de lo que se revisa antes de la anual (conciliaciones, inventarios, ajuste anual por inflación, PTU, constancias), con responsable y fecha. | LISR 76 y 150 (plazos de la anual), ya leídos. El contenido es de procedimiento. | Disponible, con cuidado de no afirmar obligaciones que dependan del caso. |
| 7 | **ISR de sueldos y salarios** | Hecha en la versión 1.1.0 (`isr-sueldos-y-salarios.xlsx`): retención del artículo 96 mensual, quincenal, decenal, semanal y diaria con el subsidio para el empleo de 2026. | Tarifas del Anexo 8 de la RMF para 2026 y subsidio para el empleo, tomados de datos-fiscales-mx (leídos del DOF); LISR 96, regla 3.12.2 y decreto del subsidio leídos en la biblioteca el 1 de diciembre de 2026. | Publicada. Para 2027 falta el Anexo 8 de la RMF para 2027 y el decreto del subsidio de 2027. |

## Lo que no conviene publicar

- **Escritos de aclaración, de respuesta a requerimientos o de defensa.** Cada uno depende del acto, de su fecha, de sus
  plazos y de la estrategia del caso; un formato genérico invita a usarlo sin criterio y puede costarle el plazo o el
  argumento a quien lo usa. Si se publica algo, que sea un instructivo de qué revisar antes de contestar, no el escrito.
- **Finiquito y liquidación** con cálculo de indemnización: la diferencia entre uno y otro, la causa de la separación y
  la integración del salario exigen criterio laboral. Se puede publicar el aguinaldo y la PTU (fila 3), no la
  indemnización.
- **Planeación o «estrategias» fiscales** de cualquier tipo: exigen el caso concreto y pueden encuadrar en esquemas
  reportables.

## Pendientes de esta tanda

- Copias de cada plantilla de Excel en Google Sheets con su enlace «…/copy», hechas desde la cuenta de Google de
  Cumplida; van en el comentario `sheets:enlaces` del README y en el catálogo de `docs/index.html`.
- Cuando el SAT publique su segundo periodo de vacaciones de 2026 y la RMF para 2027, actualizar
  `datos/inhabiles-sat.json` desde `dias-habiles-fiscales`, regenerar y subir la versión.
- Cuando el INEGI publique el INPC de noviembre de 2026 (y siguientes), actualizar `datos/inpc.json` desde
  `recargos-y-actualizacion`. El de diciembre de 2026 hace falta para el ajuste anual por inflación y para actualizar la
  CUFIN y la CUCA del ejercicio 2026: en cuanto esté, regenerar y subir la versión, para que el ejemplo ya no diga «falta».
- El por ciento de la PTU de la Comisión Nacional no está en la biblioteca: la anual de personas morales lo pide en la
  captura. Agregar la resolución a la biblioteca y luego a `datos/`.
- Copias en Google Sheets de las cinco plantillas nuevas, con su enlace «…/copy».
