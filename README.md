# 🌿 VERDECITO RV • Sistema POS de Licorería y Hoja de Coca

> **“El sabor de nuestra tierra y el mejor encuentro en cada brindis”**

Sistema de Punto de Venta (POS), control de inventario, gestión de clientes, cobros mediante QR, arqueo de caja y análisis estadístico desarrollado en **Python** con **Microsoft SQL Server**.

---

## 📊 Estado del Proyecto (Avance: 85%)

### ✅ Funcionalidades Implementadas
- **Autenticación y Roles:** Inicio de sesión con distinción de mayúsculas/minúsculas, alerta de Bloq Mayús, control de roles (`DUEÑO` y `TRABAJADOR`) y recuperación de contraseña por Gmail (SMTP).
- **Punto de Venta (POS) y Turnos de Caja:** Apertura y cierre/arqueo de caja, carrito con validación de stock en tiempo real, cobro en efectivo con cálculo de cambio, cobro mediante códigos QR y emisión de tickets `.txt`.
- **Inventario y Mermas:** CRUD completo de productos, cálculo de costos y márgenes de ganancia, alertas de stock bajo ($\le 5$ unidades) y registro de mermas.
- **Gestión de Clientes:** Registro rápido desde caja y administración por CI/NIT.
- **Reportes Ejecutivos y Estadística Aplicada:** Exportación a Word (`.docx`) y Excel (`.xlsx`), cálculo de media, mediana, moda, varianza, desviación estándar, cuartiles, probabilidad empírica $P(X)$ y gráficos estadísticos integrados.

### ⏳ Funcionalidades Pendientes (15% restante)
- Impresión directa en ticketera térmica (ESC/POS).
- Módulo de compras a proveedores y cuentas por pagar.

---

## 🛠️ Tecnologías Utilizadas
- **Lenguaje de Programación:** Python 3 (interfaz gráfica en `Tkinter` / `ttk`).
- **Base de Datos:** Microsoft SQL Server (conexión mediante `pyodbc`).
- **Librerías Adicionales:** `matplotlib`, `python-docx`, `openpyxl`, `Pillow`.

---

## 🚀 Instrucciones de Ejecución
1. Clonar el repositorio:
   ```bash
   git clone [https://github.com/rubenbautista7749-hub/verdecito-rv-pos.git](https://github.com/rubenbautista7749-hub/verdecito-rv-pos.git)
   cd verdecito-rv-pos