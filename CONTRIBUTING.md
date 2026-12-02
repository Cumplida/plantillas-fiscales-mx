# Cómo contribuir

Gracias por su interés en `plantillas-fiscales-mx`. Las primeras secciones de este documento son iguales en todos los
repositorios abiertos de Cumplida; la última dice lo propio de éste.

## Antes de empezar

- Lea el [código de conducta](CODE_OF_CONDUCT.md).
- Para un error o una propuesta, abra primero un *issue* con la plantilla que corresponda: «Error», «Error en un texto
  legal o en un dato» o «Propuesta». Un *issue* con la entrada, lo que esperaba y lo que obtuvo es igual de útil que
  una corrección.
- No incluya datos reales de personas ni de contribuyentes (RFC, CURP, nombres, CFDI, montos de un cliente): invente
  uno que reproduzca el problema.
- Una vulnerabilidad no va en un *issue* público: siga [`SECURITY.md`](SECURITY.md).

## Reglas comunes

1. **Un cambio por *pull request*,** chico y con su motivo.
2. **Todo dato oficial lleva su fuente** (DOF u otra publicación oficial), su liga y su fecha. Nunca se estima ni se
   extrapola un dato que no se ha publicado.
3. **Los textos van en español llano y de usted,** sin emojis ni signos de exclamación, y dicen por qué y qué revisar.
4. **Las pruebas del repositorio pasan** antes de pedir revisión.
5. **El cambio se anota** en [`CHANGELOG.md`](CHANGELOG.md), en la sección «Sin publicar», cuando el repositorio lo
   lleva.

## Licencia de las contribuciones

Al contribuir, usted acepta que su aportación se publique con la licencia de este repositorio (CC BY 4.0).

## En este repositorio

1. **Una plantilla se cambia en su script de [`generar/`](generar/), nunca a mano en el archivo.** La prueba «al día»
   falla si el `.xlsx` publicado no es el que genera su script.
2. **Toda cifra oficial (INPC, tasa, día inhábil, tarifa) viene de `datos/` con su liga al DOF,** copiada de la biblioteca
   abierta de Cumplida que la cotejó. Ninguna se teclea en una fórmula.
3. **Cada fórmula nueva entra con su caso** en `pruebas/` y la prueba la recalcula con LibreOffice: `python3 pruebas/probar.py`.
4. **Sólo funciones comunes a Excel, LibreOffice y Google Sheets:** nada de macros, `LET`, `LAMBDA`, `XLOOKUP` ni matrices
   dinámicas. Textos de más de 255 caracteres dentro de una fórmula se parten con `lit()` de `generar/comun.py`.
5. **El fundamento se lee en la Biblioteca fiscal de Cumplida** a la fecha del hecho y se anota con su artículo y fecha en
   la hoja «Léame».
