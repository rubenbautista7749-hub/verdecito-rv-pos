# Registro de aportes y evidencias — VERDECITO RV POS

## Propósito

Este documento organiza los aportes que Ruben Bautista Calle indicó al equipo docente y los relaciona con partes verificables del código del repositorio. No reemplaza la revisión del historial de Git ni acredita por sí solo quién escribió cada línea.

## 1. Aportes técnicos declarados por Ruben dentro de GitHub

| Área | Evidencia localizada en el código de `main` | Qué permite demostrar |
|---|---|---|
| Interfaz gráfica | `main.py`: `configurar_estilos()`, `construir_interfaz_principal()`, `construir_tab_ventas()`, `construir_tab_inventario()` | Construcción de ventanas, pestañas, formularios y componentes visuales con Tkinter. |
| Lógica del POS | `main.py`: `al_seleccionar_catalogo()`, `agregar_al_carrito()`, `quitar_del_carrito()`, `finalizar_venta()`, `procesar_registro_venta()`, `generar_ticket_txt()` | Flujo de selección de productos, carrito, cobro y generación del comprobante de texto. |
| Turnos de caja | `main.py`: `abrir_modal_apertura_turno()`, `abrir_modal_cierre_turno()`, `actualizar_barra_turno_pos()`; `database.py`: `abrir_turno_caja()`, `cerrar_turno_caja()`, `obtener_turno_abierto()`, `calcular_totales_turno()` | Apertura, seguimiento, cierre y consulta de turnos de caja. |
| Seguridad por roles | `main.py`: `validar_login()`, `construir_tab_admin_usuarios()`, `crear_nuevo_usuario_admin()`, `alternar_estado_usuario_seleccionado()`; `database.py`: `validar_usuario()`, `crear_usuario()`, `cambiar_estado_usuario()` | Inicio de sesión y administración de cuentas y estados de usuario. |
| Módulo estadístico | `main.py`: `construir_tab_estadistica()`, `calcular_resumen_estadistico()`, `actualizar_estadisticas()`, `exportar_estadistica_word()`; `database.py`: `obtener_estadisticas_ventas()` | Consulta, resumen, visualización y exportación de indicadores de ventas. |

> La existencia de estas funciones confirma que los módulos están presentes en el código. Para demostrar autoría individual de cada modificación se debe consultar el historial de commits, las revisiones y las evidencias de trabajo de cada integrante.

## 2. Actividades realizadas fuera de GitHub declaradas por Ruben

- Relevamiento de datos y necesidades del negocio.
- Definición y revisión del diseño visual de la aplicación.
- Pruebas de funcionamiento del sistema.

Para respaldar estas actividades se recomienda adjuntar en los anexos fotografías o capturas autorizadas del relevamiento, bocetos o referencias del diseño y una bitácora de pruebas con fecha, módulo probado, resultado y observaciones. No se deben presentar pruebas propuestas como si ya hubieran sido ejecutadas.

## 3. Tecnologías identificadas en el repositorio

- Python como lenguaje principal.
- Tkinter para la interfaz gráfica de escritorio.
- SQL Server como motor de base de datos.
- pyodbc para la conexión con SQL Server.
- Matplotlib para gráficos y estadísticas.
- Pillow para tratamiento de imágenes.

La lista se basa en las importaciones y componentes encontrados en el código fuente. Las versiones concretas deben confirmarse con `requirements.txt` y el entorno de ejecución.

## 4. Pendientes de verificación técnica

Durante la inspección estática se observó que `main.py` invoca `self.db.registrar_venta(...)` desde `procesar_registro_venta()`, pero no se encontró un método con ese nombre entre los métodos definidos actualmente en `database.py`. Debe revisarse y corregirse contra el esquema real de SQL Server antes de afirmar que el flujo de venta está validado.

También debe comprobarse el comportamiento de `generar_ticket_txt()` en el equipo de destino: la presencia de la función no demuestra por sí sola que el ticket se imprima automáticamente en una impresora física.

## 5. Evidencias para anexar

- [ ] Capturas de la interfaz principal y de sus módulos.
- [ ] Capturas del carrito y del proceso de venta.
- [ ] Ejemplo de ticket generado, ocultando datos personales o comerciales sensibles.
- [ ] Capturas de apertura y cierre de caja.
- [ ] Capturas de administración de usuarios y roles.
- [ ] Capturas de gráficos y reportes estadísticos.
- [ ] Bitácora de pruebas ejecutadas con resultados reales.
- [ ] Evidencias del relevamiento y del diseño visual.
- [ ] Enlaces a commits concretos que muestren las modificaciones realizadas por cada integrante.

## 6. Participación del equipo

El proyecto es desarrollado por dos integrantes: Ruben Bautista Calle y Jose Luis Villa. Cada integrante debe registrar sus propias modificaciones con su cuenta de GitHub y describirlas en commits claros. Este documento no atribuye a Jose Luis cambios que no estén respaldados por su actividad real en GitHub.

---

**Nota:** Este registro relaciona los aportes comunicados por Ruben con la estructura actual del código. Debe actualizarse cuando se incorporen nuevas funciones, se corrijan errores o se agreguen evidencias.
