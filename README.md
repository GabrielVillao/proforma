FUMIGADOCS 2.9 — FACTURAS POR LOTE Y BL POR EMBARQUE

Qué cambió:
- Una factura 26172 no bloquea la consulta del contenedor del lote 26173.
- El panel de BL muestra todos los contenedores, sus lotes, volumen y peso cuando están identificados en el documento.
- PDF.js utiliza coordenadas de la fila de la tabla: corrige BL que ordena el texto por columnas (ej. GBOLNSA4790B).
- La factura aporta datos solo al lote que corresponde; si eliges otro lote, se conservan datos propios del BL.
- El número de paneles de un lote sin factura NO se inventa ni se copia de otra factura: complétalo con documentación válida de ese lote.
- Se mantiene la confirmación manual lote–contenedor y controles de totales no individuales.

PRUEBA REAL
Factura: Balsera 001-002-000002211 (lote 26172)
BL: GBOLNSA4790B
CMAU6594748: 26172, 62.25 m³, 11070 kg, 4425 paneles de factura.
CMAU8930369: 26173, 62.25 m³, 10600 kg, PANELES NO DISPONIBLES EN EL BL.
El lote 26173 se puede visualizar sin excepción roja; para exportar aún exige paneles documentados.
La exportación no se ha autorizado automáticamente por ausencia de paneles.

NO uses documentos simulados ni valores del otro lote para certificados reales.
Para instalar: sustituye index.html, app.js, styles.css y plantillas.js en tu proyecto de prueba. No hace falta subir PDF al hosting.
