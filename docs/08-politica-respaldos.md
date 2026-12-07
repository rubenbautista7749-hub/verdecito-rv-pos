# Política inicial de respaldos

## Objetivo
Proponer un procedimiento para reducir el riesgo de pérdida de información de ventas, inventario, clientes y caja almacenada en SQL Server.

## Frecuencia propuesta
- Realizar un respaldo completo al finalizar cada jornada de operación o según la capacidad del negocio.
- Conservar copias adicionales antes de instalar una actualización importante.
- Verificar periódicamente que los archivos de respaldo puedan restaurarse.

## Almacenamiento
- Mantener al menos una copia en un medio distinto al equipo principal.
- Restringir el acceso a los respaldos a personas autorizadas.
- No publicar respaldos ni credenciales en el repositorio GitHub.
- Definir un periodo de conservación con el propietario del negocio.

## Procedimiento de verificación
1. Confirmar que el respaldo se haya generado sin errores.
2. Revisar la fecha, tamaño y ubicación del archivo.
3. Probar la restauración en una instancia de prueba, nunca sobre la base de producción.
4. Registrar fecha, responsable y resultado de la prueba.

## Registro de ejecución
| Fecha | Responsable | Tipo de respaldo | Restauración probada | Observaciones |
|---|---|---|---|---|
| Pendiente | Pendiente | Pendiente | No ejecutada | Completar cuando se aplique |

Esta política es una propuesta documental. Debe adaptarse a la versión de SQL Server, infraestructura y necesidades reales del negocio.