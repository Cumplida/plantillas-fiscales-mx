# Cambios

Todas las versiones de las plantillas, de la más reciente a la más antigua. Cada plantilla dice su versión en la hoja
«Léame».

## Sin publicar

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
