# Plan inicial de pruebas — VERDECITO RV POS

## Objetivo
Definir verificaciones funcionales para evaluar los módulos principales del sistema antes de una demostración o instalación. Los casos siguientes son pruebas propuestas; sus resultados deben completarse después de ejecutarlas.

## Casos de prueba

| ID | Módulo | Escenario | Resultado esperado |
|---|---|---|---|
| PT-01 | Acceso | Ingresar con credenciales válidas | El sistema permite el acceso y aplica el rol correspondiente. |
| PT-02 | Acceso | Ingresar con contraseña incorrecta | El acceso se rechaza y se informa el error. |
| PT-03 | Productos | Registrar un producto con datos válidos | El producto queda disponible para consulta. |
| PT-04 | Inventario | Intentar vender una cantidad superior al stock | La operación se bloquea o se solicita corregir la cantidad. |
| PT-05 | Ventas | Completar una venta válida | La venta queda registrada con sus detalles y total correcto. |
| PT-06 | Ticket | Finalizar una venta | Se genera el ticket digital correspondiente y se puede localizar. |
| PT-07 | Pagos | Registrar pago en efectivo | Se calcula correctamente el cambio, cuando corresponda. |
| PT-08 | Clientes | Registrar y consultar un cliente | Los datos quedan guardados y se recuperan correctamente. |
| PT-09 | Caja | Abrir y cerrar un turno | Se registra el turno y se puede revisar el arqueo. |
| PT-10 | Reportes | Generar un reporte de un periodo | El archivo se genera y sus datos corresponden a los registros consultados. |

## Registro de ejecución

Completar esta tabla durante las pruebas reales:

| ID | Fecha | Responsable | Resultado (Aprobado/Fallido) | Evidencia / observaciones |
|---|---|---|---|---|
| PT-01 | Pendiente | Pendiente | No ejecutado | |
| PT-02 | Pendiente | Pendiente | No ejecutado | |
| PT-03 | Pendiente | Pendiente | No ejecutado | |
| PT-04 | Pendiente | Pendiente | No ejecutado | |
| PT-05 | Pendiente | Pendiente | No ejecutado | |
| PT-06 | Pendiente | Pendiente | No ejecutado | |
| PT-07 | Pendiente | Pendiente | No ejecutado | |
| PT-08 | Pendiente | Pendiente | No ejecutado | |
| PT-09 | Pendiente | Pendiente | No ejecutado | |
| PT-10 | Pendiente | Pendiente | No ejecutado | |

## Criterios de aceptación
- No se debe marcar una prueba como aprobada sin ejecutarla.
- Cada fallo debe incluir pasos para reproducirlo y, si es posible, una captura o registro.
- Después de corregir un error, repetir el caso que falló y revisar que no se hayan afectado funciones relacionadas.
- Probar con datos de prueba y evitar alterar información real de ventas.

## Observación
La impresión directa ESC/POS y el módulo de proveedores se consideran fuera de estas pruebas iniciales mientras sigan pendientes de desarrollo.
