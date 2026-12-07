# Diccionario de datos preliminar — VERDECITO RV POS

Este documento identifica conceptos de información que el sistema necesita administrar. No sustituye el esquema real de SQL Server. Los nombres de tablas y columnas deben completarse después de contrastarlos con la base de datos del proyecto.

| Entidad conceptual | Datos que normalmente administra | Uso |
|---|---|---|
| Usuario | Identificador, nombre de usuario, credencial protegida, rol y estado | Control de acceso. |
| Producto | Identificador, nombre, descripción, precio y existencia | Catálogo e inventario. |
| Venta | Identificador, fecha, usuario, total, método de pago y referencia cuando corresponda | Cabecera de la operación. |
| Detalle de venta | Producto, cantidad, precio aplicado y subtotal | Desglose de productos vendidos. |
| Cliente | Identificador y datos de contacto disponibles | Asociación y consulta de clientes. |
| Turno de caja | Usuario, apertura, cierre, importes y estado | Control de caja. |
| Movimiento de caja | Tipo, importe, fecha y observación | Seguimiento de entradas y salidas. |
| Merma | Producto, cantidad, fecha y motivo | Control de pérdidas de inventario. |

## Reglas de integridad a verificar
- Cada detalle de venta debe estar asociado a una venta existente.
- Las cantidades y precios deben ser válidos y no negativos.
- La existencia no debe disminuir por debajo del límite permitido por las reglas del negocio.
- Los registros relacionados deben actualizarse de forma consistente.
- Los identificadores deben ser únicos y las relaciones deben contar con restricciones apropiadas.

## Pendiente de validación
Completar nombres reales de tablas, columnas, tipos de datos, claves primarias y foráneas mediante inspección del esquema SQL Server. No asumir que estos nombres conceptuales son los nombres físicos de la base de datos.