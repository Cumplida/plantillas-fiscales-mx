# Cambios

Todas las versiones de las plantillas, de la más reciente a la más antigua. Cada plantilla dice su versión en la hoja
«Léame».

## Sin publicar

## 1.2.0 — 2026-12-01

Segunda tanda: los papeles de trabajo de la declaración anual del ejercicio 2026 y la calculadora de honorarios.

- **Anual de personas morales** (`papel-de-trabajo-anual-personas-morales.xlsx`): régimen general, ejercicio 2026.
  Utilidad o pérdida fiscal (LISR 9 y 57), pérdidas de ejercicios anteriores actualizadas en sus dos tramos y aplicadas
  de la más antigua a la más reciente, resultado fiscal, ISR a cargo o a favor ajustado a pesos, coeficiente de utilidad
  (LISR 14), conciliación contable-fiscal, renta gravable de la PTU (LISR 9 y 28, fr. XXX) y CUFIN y CUCA con sus
  movimientos y actualizaciones (LISR 77 y 78). No aplica los artículos 78-A a 78-E, que rigen desde 2027.
- **Ajuste anual por inflación** (`papel-de-trabajo-ajuste-anual-por-inflacion.xlsx`): LISR 44 a 46, saldos mensuales,
  factor de ajuste anual y ejercicios menores de doce meses.
- **Depreciación fiscal** (`papel-de-trabajo-depreciacion-fiscal.xlsx`): LISR 31 a 36, hasta 30 activos con su catálogo
  de por cientos máximos, meses completos de uso, montos máximos, bajas y actualización con el INPC.
- **Anual de personas físicas** (`papel-de-trabajo-anual-personas-fisicas.xlsx`): LISR 152 con sueldos, actividad
  empresarial y profesional, arrendamiento, intereses y dividendos; deducciones personales con su tope (LISR 151),
  colegiaturas, cuentas especiales para el ahorro y anual del RESICO (LISR 113-F) en su hoja.
- **Calculadora de honorarios del despacho** (`calculadora-de-honorarios-del-despacho.xlsx`): costo por hora productiva,
  horas y precio sugerido por cliente y tablero de la cartera; sin cifras de mercado.
- En las plantillas con INPC, un criterio a elegir para los índices del factor (los meses que nombra la LISR o el mes
  anterior del CFF 17-A) y truncar o redondear al diezmilésimo.
- Datos nuevos en `datos/`: `uma.json`, `salarios-minimos.json` y `tarifa-resico-personas-fisicas-anual.json`, copiados
  de datos-fiscales-mx. Pruebas nuevas contra `pruebas/casos/anuales.json`.
- La hoja «Léame» de todas las plantillas dice la versión 1.2.0.

## 1.1.0 — 2026-12-01

- **ISR de sueldos y salarios** (`isr-sueldos-y-salarios.xlsx`): retención del artículo 96 de la LISR de hasta 40
  pagos mensuales, quincenales, decenales, semanales o diarios, con las cinco tarifas del Anexo 8 de la RMF para 2026 y
  el subsidio para el empleo de 2026 (enero con 15.59 % de la UMA 2025); hoja «Paso a paso» con el fundamento de cada
  paso. Probada contra los casos de calculadoras-de-nomina-mx.
- Datos nuevos en `datos/`: `tarifas-isr.json` y `subsidio-para-el-empleo.json`, copiados de datos-fiscales-mx.
- La hoja «Léame» de todas las plantillas dice la versión 1.1.0.

## 1.0.0 — 2026-12-01

Primera tanda: cinco plantillas de Excel y dos formatos de Word.

- **Control de cartera del despacho** (`control-de-cartera-del-despacho.xlsx`): clientes, guía de obligaciones por
  régimen, declaraciones mensuales con vencimiento y semáforo, anual, e.firma, opinión de cumplimiento y tablero.
- **Recargos y actualización** (`recargos-y-actualizacion.xlsx`): CFF 17-A y 21 paso a paso, INPC de julio de 2018 a
  octubre de 2026 y tasas de 2021 a 2027.
- **Plazos en días hábiles** (`plazos-en-dias-habiles.xlsx`): CFF 12 y 135 con los días inhábiles del SAT de 2022 a
  2026; cinco tipos de cálculo y revisión de fechas.
- **Papel de trabajo del IVA mensual** (`papel-de-trabajo-iva-mensual.xlsx`): doce meses en flujo, proporción por actos
  exentos, retenciones y saldo a favor que se arrastra; papel del mes para imprimir.
- **Validar una lista de RFC** (`validar-lista-de-rfc.xlsx`): hasta 1,000 RFC con el algoritmo y los mensajes de rfc-mx.
- **Solicitud de documentos al cliente** (`solicitud-de-documentos-al-cliente.docx`) y **Carta de encargo del
  despacho** (`carta-de-encargo-del-despacho.docx`).
- Pruebas de fórmulas con LibreOffice sin interfaz contra los casos de las bibliotecas abiertas y un cálculo aparte en
  Python; CI en cada cambio.
