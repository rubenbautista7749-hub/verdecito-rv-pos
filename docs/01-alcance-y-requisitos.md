# Alcance y requisitos — VERDECITO RV POS

## Propósito
VERDECITO RV POS es un sistema de punto de venta de escritorio orientado a apoyar la operación de una licorería. De acuerdo con la descripción del proyecto, reúne funciones de autenticación y roles, ventas, turnos de caja, inventario, mermas, clientes y reportes.

## Alcance funcional documentado
- Autenticación de usuarios y control de roles.
- Registro de ventas mediante carrito y validación de existencias.
- Registro de pagos en efectivo y mediante QR.
- Emisión de tickets digitales en formato TXT.
- Apertura y cierre de turnos de caja y arqueo.
- Administración de productos e inventario.
- Registro de mermas.
- Administración de clientes.
- Exportación de reportes a Word y Excel y visualización de estadísticas.

## Funciones identificadas como pendientes
La descripción del repositorio identifica como pendientes la impresión directa en ticketera térmica ESC/POS y el módulo de compras a proveedores y cuentas por pagar.

## Requisitos funcionales iniciales
1. El sistema debe permitir el acceso de usuarios autorizados.
2. Debe permitir registrar y administrar productos.
3. Debe permitir registrar ventas y asociar sus detalles.
4. Debe generar un comprobante digital de la venta cuando el proceso termine correctamente.
5. Debe permitir consultar información de clientes.
6. Debe registrar la apertura y cierre de caja.
7. Debe ofrecer reportes de ventas e inventario según las funciones implementadas.

## Requisitos no funcionales a considerar
- La interfaz debe ser comprensible para personal de caja.
- Los registros deben conservar consistencia en la base de datos.
- Los errores deben comunicarse sin perder silenciosamente la información.
- El acceso a funciones administrativas debe respetar los roles.
- Deben establecerse procedimientos de respaldo de la base de datos.

## Fuera del alcance actual
No se considera implementada la impresión térmica directa ni la gestión de proveedores hasta que esas funciones sean desarrolladas y probadas.

> Este documento es una especificación inicial. Los requisitos deben validarse con los usuarios del negocio y contrastarse con el comportamiento real de cada módulo.
