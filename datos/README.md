# Datos que usan las plantillas

Copiados tal cual de las bibliotecas abiertas de Cumplida, donde se cotejaron valor por valor contra su publicación
oficial. Cada registro trae su liga al DOF. Licencia CC BY 4.0.

| Archivo | Qué trae | De dónde viene |
| --- | --- | --- |
| `inpc.json` | INPC mensual de julio de 2018 a octubre de 2026, con la nota del DOF de cada mes | [recargos-y-actualizacion](https://github.com/Cumplida/recargos-y-actualizacion) (`datos/inpc.json`), consultado el 1 de diciembre de 2026 |
| `tasas-de-recargos.json` | Tasa mensual de recargos por prórroga de la Ley de Ingresos de 2021 a 2027 | [recargos-y-actualizacion](https://github.com/Cumplida/recargos-y-actualizacion) (`datos/tasas-de-recargos.json`) |
| `tarifas-isr.json` | Tarifas del ISR del Anexo 8 de la RMF para 2026 (diaria, de 7, 10 y 15 días, mensual y anual), con su liga al DOF | [datos-fiscales-mx](https://github.com/Cumplida/datos-fiscales-mx) (`datos/tarifas-isr.json`), consultado el 1 de diciembre de 2026 |
| `subsidio-para-el-empleo.json` | Subsidio para el empleo de 2026 (enero y febrero a diciembre): porcentaje, UMA mensual y tope | [datos-fiscales-mx](https://github.com/Cumplida/datos-fiscales-mx) (`datos/subsidio-para-el-empleo.json`) |
| `uma.json` | Valor diario, mensual y anual de la UMA de cada año, con su DOF | [datos-fiscales-mx](https://github.com/Cumplida/datos-fiscales-mx) (`datos/uma.json`), consultado el 1 de diciembre de 2026 |
| `salarios-minimos.json` | Salario mínimo general diario por zona (general y frontera norte), con su DOF | [datos-fiscales-mx](https://github.com/Cumplida/datos-fiscales-mx) (`datos/salarios-minimos.json`) |
| `tarifa-resico-personas-fisicas-anual.json` | Tabla anual del RESICO de personas físicas (LISR 113-F) de 2026 y de 2027 | [datos-fiscales-mx](https://github.com/Cumplida/datos-fiscales-mx) (`datos/tarifa-resico-personas-fisicas-anual.json`) |
| `inhabiles-sat.json` | Días inhábiles y vacaciones generales del SAT de 2022 a 2026 (regla 2.1.6 de la RMF de cada año) | [dias-habiles-fiscales](https://github.com/Cumplida/dias-habiles-fiscales) (`datos/inhabiles-sat.json`), corte al 1 de diciembre de 2026 |

Para actualizarlos, se copian de nuevo desde su biblioteca, se regeneran las plantillas (`python3 generar/todo.py`) y
se corren las pruebas (`python3 pruebas/probar.py`).
