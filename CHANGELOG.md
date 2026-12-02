# Cambios

Todas las versiones de las plantillas, de la más reciente a la más antigua. Cada plantilla dice su versión en la hoja
«Léame».

## Sin publicar

## 1.2.1 — 2026-12-01

Corrección de tres errores de cálculo que encontró un fiscalista en una revisión independiente de las plantillas contra
la ley. Los tres estaban desde la versión 1.2.0, la primera que incluyó estas plantillas. Si usó alguna de ellas, rehaga
el cálculo con esta versión.

- **Anual de personas físicas: los topes de funerales y de aportaciones de retiro se calculaban con el salario mínimo,
  no con la UMA.** El artículo 151 de la LISR los escribe en «salarios mínimos generales del área geográfica del
  contribuyente elevados al año» (fracciones II y V), pero el artículo tercero transitorio del decreto de desindexación
  del salario mínimo (DOF del 27 de enero de 2016) manda entender esas menciones referidas a la UMA. La 1.2.0 usaba el
  salario mínimo del área geográfica: con el de 2026 de la zona general, un tope de funerales de $114,989.60 y uno de
  retiro de $574,948.00 (con el de la zona libre de la frontera norte, más altos todavía). Ahora: funerales hasta una
  UMA anual ($42,794.64 en 2026) y retiro hasta el 10 % de los ingresos acumulables sin exceder de cinco UMA anuales ($213,973.20). Se quitó la
  captura del área geográfica, que ya no se usa. Afectaba a quien capturó funerales mayores que una UMA anual o
  aportaciones de retiro mayores que cinco UMA anuales (con ingresos suficientes): la deducción salía mayor y el ISR
  menor.
- **Anual de personas morales y depreciación fiscal: la opción «Mes anterior (CFF 17-A)» para los índices del factor
  de actualización no tiene fundamento y se quitó.** La 1.2.0 afirmaba que el primer párrafo del CFF 17-A dice cómo se
  obtiene el factor de las pérdidas, la depreciación, la CUFIN y la CUCA. No es así: ese párrafo es para actualizar
  contribuciones, aprovechamientos y devoluciones; el factor de las actualizaciones de la LISR lo da su artículo 6,
  fracción II (INPC del mes más reciente del periodo entre el del mes más antiguo), como lo resolvió la Segunda Sala de
  la SCJN en las jurisprudencias 2a./J. 29/2000 y 2a./J. 30/2000 (registros 192103 y 192102). Cada actualización nombra
  su periodo: pérdidas, LISR 57; depreciación, LISR 31; CUFIN, LISR 77; CUCA, LISR 78; el ajuste anual por inflación
  tiene su propio factor en LISR 44, fracción III. Ahora hay un solo criterio, el de la LISR, que ya era el de omisión:
  sólo cambia el resultado de quien eligió «Mes anterior».
- **Depreciación fiscal: un automóvil con monto original igual o menor que el máximo, al venderse, no deducía la parte
  aún no deducida.** El penúltimo párrafo del artículo 31 de la LISR excluye de esa deducción sólo a los bienes
  parcialmente deducibles (artículo 36, fracción II): el automóvil cuyo monto original excede $175,000 ($250,000 si es
  eléctrico o híbrido). La 1.2.0 trataba como parcialmente deducible a todo automóvil. Ejemplo del revisor: auto de
  $150,000 en uso desde febrero de 2024 y vendido en agosto de 2026: debe deducir $78,125 en 2026 (la 1.2.0 deducía
  $21,875).
- Avisos de criterio más claros, sin cambiar el cálculo: en la anual de personas morales, que la ganancia por enajenación
  de activos fijos no debe restar otra vez el saldo pendiente que ya deduce la hoja de depreciación; en la anual de
  personas físicas, qué ingresos suma la base del 15 % del tope de deducciones personales y cuáles de esas sumas son
  criterio de la plantilla.
- Pruebas nuevas con los casos del revisor (`pruebas/casos/anuales.json`), con la cifra esperada escrita en el caso además
  del cálculo de referencia.
- La hoja «Léame» de todas las plantillas dice la versión 1.2.1.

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
