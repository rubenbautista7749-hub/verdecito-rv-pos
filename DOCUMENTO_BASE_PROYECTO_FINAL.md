# DOCUMENTO BASE DEL PROYECTO FINAL
## VERDECITO RV POS — Sistema de punto de venta y gestión para licorería

**Equipo:** VERDECITO DEV  
**Integrantes:** Ruben Bautista Calle (`rubenbautista7749-hub`) y Jose Luis Villa (`josevillano678-tech`)  
**Repositorio:** https://github.com/rubenbautista7749-hub/verdecito-rv-pos

## Introducción
VERDECITO RV POS es una aplicación de escritorio orientada a apoyar la administración de una licorería mediante funciones de punto de venta, inventario, clientes, caja y reportes. Este documento constituye una primera versión académica. Los costos y precios son estimaciones de trabajo que deberán validarse con cotizaciones y usuarios reales.

# 1. Organización del equipo de trabajo

## 1.1 Nombre del equipo
**VERDECITO DEV**.

## 1.2 Integrantes, roles y responsabilidades
El equipo está conformado por dos personas, tal como muestra la sección de colaboradores del repositorio.

| Integrante y cuenta GitHub | Rol principal | Responsabilidades |
|---|---|---|
| Ruben Bautista Calle — `rubenbautista7749-hub` | Coordinación, análisis y desarrollo | Coordinar actividades, analizar necesidades, priorizar funcionalidades, participar en la programación, integrar avances y preparar presentaciones. |
| Jose Luis Villa — `josevillano678-tech` | Desarrollo, base de datos y pruebas | Participar en programación, revisar consultas y estructura SQL Server, probar registros y procesos, documentar resultados y reportar errores. |

Los roles son áreas principales, no exclusivas. Ambos integrantes colaboran en análisis, programación, pruebas, documentación y decisiones técnicas.

## 1.3 Distribución de tareas
- Análisis de necesidades y planificación: ambos integrantes.
- Interfaz y lógica de negocio: desarrollo compartido, distribuyendo módulos.
- Base de datos: revisión de tablas, consultas, integridad y conexión.
- Pruebas: inicio de sesión, productos, inventario, ventas, tickets, clientes, caja y reportes.
- Documentación: redacción, evidencias y registro de cambios.

## 1.4 Coordinación y trabajo colaborativo
Se realizarán reuniones presenciales o virtuales para revisar avances y resolver dificultades. Git y GitHub servirán para organizar versiones, ramas y revisiones. El equipo mantendrá una lista de tareas y un registro de errores. Antes de incorporar cambios a la rama principal se revisará su funcionamiento.

# 2. Descripción del problema a resolver

## 2.1 Antecedentes y contexto
Las licorerías administran diariamente productos, precios, existencias, ventas, clientes y movimientos de caja. Cuando estas actividades se llevan manualmente o con herramientas separadas, la información puede dispersarse y las consultas requieren más tiempo. VERDECITO RV POS busca centralizar estos procesos en una aplicación de escritorio conectada a una base de datos.

## 2.2 Situación problemática
El registro manual o poco integrado puede ocasionar errores en ventas, diferencias entre inventario físico y registrado, demoras en la atención, dificultad para consultar operaciones anteriores y falta de información resumida para tomar decisiones. Estas situaciones son problemas que la propuesta pretende reducir; su frecuencia concreta debe confirmarse mediante entrevistas u observación en el negocio.

## 2.3 Personas afectadas
- Propietarios y administradores: necesitan revisar ventas, inventario, caja y resultados.
- Cajeros y trabajadores: requieren registrar operaciones y consultar productos rápidamente.
- Clientes: pueden beneficiarse de una atención más organizada y comprobantes de compra.
- Responsables de inventario: necesitan registrar productos, ajustes y mermas.

## 2.4 Relevancia
Centralizar la información puede facilitar el control diario, reducir tareas repetitivas y proporcionar datos útiles para la toma de decisiones. La utilidad real dependerá de una implementación correcta y del uso constante del sistema.

# 3. Objetivos específicos
1. Implementar autenticación y control de roles para limitar el acceso según el tipo de usuario.
2. Desarrollar funciones para registrar, modificar, consultar y controlar productos del inventario.
3. Implementar el registro de ventas con productos, cantidades, precios, método de pago y total.
4. Generar un ticket digital al completar correctamente una venta.
5. Incorporar la gestión de clientes para registrar y consultar sus datos.
6. Facilitar la apertura, cierre y arqueo de caja mediante el registro de movimientos.
7. Generar reportes y estadísticas para consultar y analizar las ventas.
8. Ejecutar pruebas funcionales de los módulos principales y corregir los errores detectados.

# 6. Investigación y justificación tecnológica

## 6.1 Tecnología principal: Python
Se selecciona Python por su legibilidad, facilidad de mantenimiento y disponibilidad de bibliotecas para desarrollar interfaces, conectarse a bases de datos, procesar información y generar reportes.

## 6.2 Herramientas utilizadas
| Tecnología | Uso | Justificación |
|---|---|---|
| Python 3 | Lógica del sistema | Lenguaje versátil y con amplio ecosistema. |
| Tkinter/ttk | Interfaz gráfica | Permite crear ventanas, formularios y controles de escritorio. |
| Microsoft SQL Server | Base de datos | Almacena y permite consultar información estructurada. |
| pyodbc | Conexión Python-SQL Server | Permite comunicarse con bases de datos mediante ODBC. |
| Pillow | Imágenes | Facilita cargar y mostrar imágenes en la interfaz. |
| Matplotlib | Gráficos | Representa visualmente datos y estadísticas. |
| python-docx y openpyxl | Reportes | Permiten generar documentos Word y hojas Excel. |

## 6.3 Justificación técnica
La combinación responde al tipo de solución: una aplicación de escritorio para las operaciones de un comercio. Python contiene la lógica, Tkinter proporciona la interfaz y SQL Server almacena los datos; pyodbc conecta la aplicación con la base de datos. La estructura permite mantener y ampliar los módulos gradualmente.

## 6.4 Posibilidades futuras y limitaciones
Se consideran como mejoras la impresión directa en impresoras térmicas ESC/POS, compras a proveedores y cuentas por pagar, respaldos, mejoras de seguridad y soporte para varios puestos. La aplicación requiere instalación y configuración en los equipos. La descripción actual del proyecto señala como pendientes la impresión térmica directa y el módulo de proveedores.

# 7. Análisis de impacto y usuarios finales

## 7.1 Usuarios y beneficios
Los usuarios principales serían propietarios, administradores y trabajadores de licorerías. El propietario podría consultar ventas, inventario, caja y reportes; los trabajadores registrarían operaciones y consultarían productos; los clientes podrían recibir una atención más organizada y un comprobante.

## 7.2 Precio propuesto
Como estimación académica preliminar, se propone evaluar un precio de **Bs 2.500 a Bs 4.000** por instalación personalizada, configuración inicial y capacitación básica. No es un precio de mercado verificado: dependerá de módulos, equipos, soporte, mantenimiento y necesidades del cliente.

## 7.3 Comercialización en Cochabamba
Podría existir una oportunidad entre pequeños comercios que necesiten organizar ventas e inventario, pero no se puede afirmar que la venta sería fácil sin un estudio de mercado. Se recomienda entrevistar a propietarios, conocer sus métodos actuales, identificar competidores, consultar su presupuesto y presentar una demostración. La capacitación y el soporte serán factores importantes.

## 7.4 Impacto potencial
El sistema podría ayudar a ordenar operaciones, reducir errores de registro y facilitar el seguimiento del inventario. Para evaluar resultados se pueden medir el tiempo de registro de ventas, diferencias de inventario, errores detectados y tiempo para generar reportes.

# 8. Estimación de costos y factibilidad

## 8.1 Costos preliminares
Valores referenciales para un escenario de instalación; no son cotizaciones ni gastos confirmados.

| Recurso | Descripción | Costo estimado |
|---|---|---:|
| Computadora | Si el negocio no dispone de una | Bs 3.500 |
| Impresora térmica | Si se requiere impresión física | Bs 700 |
| Instalación y configuración | Preparación del entorno y conexión | Bs 300 |
| Capacitación | Orientación inicial | Bs 200 |
| Desarrollo y adaptación | Ajustes según el negocio | Bs 2.000 |
| **Total referencial** | | **Bs 6.700** |

Si el negocio ya cuenta con computadora, el costo disminuye. La impresora es opcional mientras se utilice el ticket digital. Los importes deben actualizarse mediante cotizaciones locales.

## 8.2 Recursos tecnológicos
Computadora compatible, Python y dependencias, SQL Server, controlador ODBC, conexión de red cuando corresponda y medio externo para copias de seguridad. Impresora térmica solo si se habilita impresión física.

## 8.3 Recursos humanos
Los dos integrantes participan en análisis, desarrollo, pruebas y documentación. En una implementación real también se requiere colaboración del propietario y capacitación de los trabajadores.

## 8.4 Otros recursos
Tiempo de capacitación, mantenimiento y soporte, energía eléctrica, conectividad cuando sea necesaria y medios de respaldo y recuperación.

## 8.5 Factibilidad
- **Técnica:** las tecnologías seleccionadas permiten desarrollar la solución; se debe validar la configuración de la base de datos y la conexión.
- **Económica:** puede ser viable si el negocio ya dispone de equipo y el costo de instalación y mantenimiento se ajusta a su presupuesto.
- **Operativa:** los módulos responden a tareas habituales de una licorería; se necesita capacitación y una interfaz comprensible.
- **Conclusión preliminar:** el proyecto es potencialmente factible para un comercio pequeño, sujeto a pruebas reales, validación de usuarios y corrección de errores.

# Anexos

Completar esta sección con evidencias auténticas. No presentar capturas, entrevistas ni resultados que no se hayan realizado.

## Anexo A. Evidencias de la aplicación
Agregar capturas propias de inicio de sesión, menú principal, productos, inventario, ventas, ticket digital, clientes, caja y reportes.

## Anexo B. Evidencias técnicas
Agregar estructura de carpetas, fragmentos de código, diseño de base de datos, consultas SQL y evidencias de pruebas y corrección de errores.

## Anexo C. Investigación
Agregar entrevistas o preguntas realizadas a comerciantes, cotizaciones de equipos, documentación consultada y resultados de pruebas con usuarios, si se realizan.

## Anexo D. Trabajo colaborativo
Agregar capturas de reuniones, distribución de tareas, commits, ramas y revisiones realizadas por Ruben y Jose Luis. La captura de GitHub que muestra los dos colaboradores puede incorporarse aquí como evidencia de la conformación del equipo.

## Anexo E. Uso de IA
Incluir preguntas o prompts realmente utilizados, indicar qué contenido recibió asistencia de IA y qué partes fueron verificadas, adaptadas y aprobadas por los integrantes.

Ejemplo de prompt: “Ayuda a estructurar la descripción del problema, objetivos, justificación tecnológica, usuarios y costos preliminares de un sistema POS para una licorería”.

# Referencias bibliográficas y documentación técnica
- Python Software Foundation. *Python Documentation*. https://docs.python.org/3/
- Python Software Foundation. *Tkinter*. https://docs.python.org/3/library/tkinter.html
- Microsoft. *SQL Server Documentation*. https://learn.microsoft.com/sql/
- Microsoft. *ODBC Driver for SQL Server*. https://learn.microsoft.com/sql/connect/odbc/
- pyodbc. *Documentation*. https://github.com/mkleehammer/pyodbc
- Matplotlib. *Documentation*. https://matplotlib.org/stable/
- python-docx. *Documentation*. https://python-docx.readthedocs.io/
- openpyxl. *Documentation*. https://openpyxl.readthedocs.io/

## Declaración del equipo
Este documento representa una primera versión de la propuesta VERDECITO RV POS. Ruben Bautista Calle y Jose Luis Villa se comprometen a revisar el contenido, validar los datos técnicos y económicos, completar los anexos con evidencias propias y realizar las mejoras indicadas por el docente.

**Ruben Bautista Calle** — Coordinación, análisis y desarrollo.  
**Jose Luis Villa** — Desarrollo, base de datos y pruebas.
