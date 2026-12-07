# Criterios de aceptación — VERDECITO RV POS

Estos criterios permiten evaluar si las funciones principales cumplen su propósito. Deben ejecutarse en un entorno de prueba y documentarse con evidencia.

| Módulo | Criterio de aceptación |
|---|---|
| Autenticación | Un usuario autorizado puede ingresar y un usuario con credenciales incorrectas no obtiene acceso. |
| Roles | Las opciones restringidas no están disponibles para usuarios sin permisos. |
| Productos | Se puede registrar y consultar un producto con información válida. |
| Inventario | Los cambios de existencia quedan reflejados correctamente. |
| Ventas | El total corresponde a la suma de los subtotales de los productos. |
| Validación de stock | No se confirma una venta que incumple las reglas de disponibilidad. |
| Ticket digital | Una venta completada produce un comprobante con identificador, fecha, detalle y total correctos. |
| Clientes | Los datos guardados pueden consultarse posteriormente. |
| Caja | La apertura y el cierre conservan los importes y el usuario responsable. |
| Reportes | Los resultados corresponden al periodo y filtros seleccionados. |

## Evidencia requerida
Para cada criterio registrar:
- Fecha de ejecución.
- Responsable de la prueba.
- Datos utilizados (sin información personal real innecesaria).
- Resultado observado.
- Captura o evidencia.
- Incidencias encontradas y referencia al cambio que las corrigió.

## Estado
Los criterios están definidos, pero no se declaran aprobados hasta que el equipo los ejecute en la aplicación.