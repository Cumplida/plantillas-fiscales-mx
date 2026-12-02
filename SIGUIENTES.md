# Segunda tanda

Las plantillas que siguen, en orden de prioridad: primero lo que más se busca y ya tiene fuente, después lo que espera
una publicación oficial. Cada una entra con su script en `generar/`, sus casos en `pruebas/` y su fundamento leído en la
Biblioteca fiscal de Cumplida a la fecha del hecho. Nada se teclea de memoria: si la fuente no está, la plantilla espera.

| # | Plantilla | Qué haría | Fuente que necesita | Estado de la fuente |
| --- | --- | --- | --- | --- |
| 1 | **Calendario fiscal 2027** (`.xlsx` y archivo de calendario `.ics`) | Los vencimientos de 2027 por obligación y por régimen, prorrogados al día hábil, para importar a Google Calendar u Outlook. | Regla 2.1.6 de la RMF para 2027 (días inhábiles y vacaciones del SAT); los artículos del día 17 ya leídos para la cartera (LISR 14, 106, 113-E, 116; LIVA 5-D y 32, fr. VIII); LISR 76 y 150 para la anual. | La RMF para 2027 se publica en el DOF a fines de diciembre de 2026: generar en cuanto esté en la biblioteca y en `dias-habiles-fiscales`. Es lo más buscado en diciembre y enero. |
| 2 | **Pago provisional de personas morales** | Coeficiente de utilidad, ingresos nominales, PTU pagada, pérdidas por amortizar actualizadas y pago a cargo del mes (LISR 14). | LISR 14 y 9 (tasa); CFF 17-A e INPC para actualizar pérdidas (ya están en este repositorio). | Disponible: se puede construir ya. |
| 3 | **Aguinaldo y PTU** | Aguinaldo proporcional y su parte exenta; reparto de la PTU por días y por salarios. | LFT 87 y 117 a 131; LISR 93 (exentos en UMA) y 9 (renta gravable para la PTU); valor de la UMA vigente (DOF del INEGI); para la retención, la tarifa del artículo 96 (Anexo 8 de la RMF). | Falta en la biblioteca la tarifa del Anexo 8 (en el DOF va como imagen) y el valor de la UMA. Sin ellas sólo se puede publicar el reparto, no la retención. |
| 4 | **Depreciación fiscal** | Deducción anual de inversiones por tipo de bien, con su actualización por INPC (mitad del periodo) y el monto pendiente. | LISR 31 a 35 (porcientos máximos), 36 (montos máximos de automóviles); CFF 17-A e INPC. | Leer los porcientos y montos en la biblioteca antes de capturarlos; el INPC ya está. |
| 5 | **Conciliación de CFDI contra contabilidad** | Pegar el reporte de CFDI emitidos y recibidos (descarga del SAT) y la balanza o el auxiliar, y ver qué no cuadra por RFC y por mes. | No requiere disposición: es aritmética de cruce. Opcional: catálogos del Anexo 20 para tipo de comprobante y método de pago. | Disponible. Es justo lo que Cumplida hace sola cada día: buena entrada al producto. |
| 6 | **Checklist de cierre anual** | Lista de lo que se revisa antes de la anual (conciliaciones, inventarios, ajuste anual por inflación, PTU, constancias), con responsable y fecha. | LISR 76 y 150 (plazos de la anual), ya leídos. El contenido es de procedimiento. | Disponible, con cuidado de no afirmar obligaciones que dependan del caso. |
| 7 | **ISR de sueldos y salarios** (quedó fuera de la primera tanda) | Retención del artículo 96 mensual, quincenal y semanal con la tarifa y el subsidio para el empleo vigentes. | Tarifa del artículo 96 de la LISR en el Anexo 8 de la RMF para 2026; decreto del subsidio para el empleo (en la biblioteca: artículos Primero a Tercero y transitorios del 31 de diciembre de 2025, que lo fijan en un porcentaje del valor mensual de la UMA); valor de la UMA. | El 1 de diciembre de 2026 la biblioteca no tenía la tarifa (en el artículo 96 aparece «Publicado como imagen en el DOF») ni el Anexo 8, ni el valor de la UMA. Cargarlos a la biblioteca primero. |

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
  `recargos-y-actualizacion`.
