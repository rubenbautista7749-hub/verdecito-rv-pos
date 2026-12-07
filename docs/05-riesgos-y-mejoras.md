# Riesgos, mantenimiento y mejoras futuras — VERDECITO RV POS

## Riesgos principales

| Riesgo | Posible efecto | Medida preventiva o correctiva |
|---|---|---|
| Pérdida o daño de la base de datos | Pérdida de ventas, clientes o inventario | Establecer copias de seguridad periódicas y probar su restauración. |
| Configuración incorrecta de conexión | La aplicación no puede acceder a los datos | Documentar servidor, base de datos, controlador y permisos sin publicar contraseñas. |
| Errores durante una venta | Registros incompletos o diferencias de stock | Usar transacciones, validaciones y pruebas de regresión. |
| Acceso no autorizado | Exposición o modificación de información | Aplicar roles, contraseñas seguras y permisos mínimos. |
| Fallo del equipo | Interrupción de las operaciones | Mantener respaldos y un procedimiento de recuperación. |
| Falta de capacitación | Errores de operación | Preparar una guía y capacitar a los usuarios. |

## Mantenimiento recomendado
- Revisar periódicamente los errores reportados.
- Mantener dependencias y controladores compatibles.
- Respaldar la base de datos y verificar que las copias puedan restaurarse.
- Probar los procesos de venta, inventario y caja después de cada cambio importante.
- Documentar cada modificación relevante en GitHub.

## Mejoras futuras priorizadas
1. Completar y validar la generación del ticket en todos los escenarios de venta.
2. Implementar impresión directa en impresora térmica mediante ESC/POS.
3. Incorporar compras a proveedores y cuentas por pagar.
4. Mejorar el monitoreo y registro de errores.
5. Formalizar copias de seguridad y recuperación.
6. Revisar la seguridad de credenciales y configuración.
7. Evaluar la operación desde más de un equipo, si el negocio lo requiere.

## Indicadores para evaluar el sistema
- Porcentaje de ventas que terminan correctamente.
- Cantidad de errores reportados por periodo.
- Diferencias detectadas entre inventario físico y sistema.
- Tiempo promedio de registro de una venta.
- Tiempo necesario para generar reportes.
- Frecuencia de realización y éxito de respaldos.

## Seguimiento del equipo
Cada mejora deberá tener una descripción, responsable, evidencia de prueba y commit asociado. No se considerará terminada una tarea hasta verificar el cambio en la aplicación o en la documentación correspondiente.
