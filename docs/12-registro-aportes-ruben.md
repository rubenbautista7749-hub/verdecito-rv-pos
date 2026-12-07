# Registro de aportes técnicos — Ruben Bautista Calle

Este documento organiza los aportes que Ruben Bautista Calle declara haber realizado en el proyecto, y los relaciona con componentes que se encuentran en el código fuente de la rama principal. La presencia de una función en el repositorio permite identificar evidencia técnica del módulo, pero no demuestra por sí sola quién escribió cada línea ni cuándo se desarrolló.

## 1. Aportes dentro de GitHub: componentes del sistema

| Aporte declarado | Evidencia localizada en el código | Qué permite demostrar |
|---|---|---|
| Interfaz gráfica | `main.py`: clase `LicoreriaApp`, métodos `configurar_estilos`, `crear_tarjeta_tech`, `crear_input_tech`, `mostrar_login` y constructores de pestañas | La aplicación utiliza Tkinter/ttk y define estilos, ventanas, formularios y pantallas. |
| Lógica del POS | `main.py`: `construir_tab_ventas`, `finalizar_venta`, `procesar_registro_venta` y `generar_ticket_txt`; `database.py`: operaciones de persistencia relacionadas con ventas | Se identifica el flujo de carrito, confirmación de venta y generación de ticket digital. |
| Turnos de caja | `main.py`: `actualizar_barra_turno_pos`, `abrir_modal_apertura_turno`, `abrir_modal_cierre_turno`; `database.py`: `obtener_turno_abierto`, `abrir_turno_caja`, `calcular_totales_turno`, `cerrar_turno_caja` y `obtener_historial_turnos` | Se identifica el flujo de apertura, cálculo, cierre e historial de turnos. |
| Seguridad por roles | `main.py`: `validar_login` y pantallas de administración de usuarios; `database.py`: `validar_usuario`, `obtener_todos_usuarios`, `crear_usuario` y `cambiar_estado_usuario` | Se identifica autenticación de usuarios y administración de roles/estados. |
| Módulo estadístico | `main.py`: `construir_tab_estadistica`, `calcular_resumen_estadistico`, `actualizar_estadisticas` y `exportar_estadistica_word`; `database.py`: `obtener_estadisticas_ventas`; además se utiliza Matplotlib | Se identifican cálculos estadísticos, visualización gráfica y exportación de resultados. |

## 2. Aportes realizados fuera de GitHub

Ruben declara haber realizado las siguientes actividades durante el desarrollo:

- Relevamiento de datos y necesidades del negocio.
- Diseño visual de la interfaz y definición de su presentación.
- Pruebas de funcionamiento de los módulos.

Estas actividades pueden no generar commits. Para respaldarlas en una presentación académica se recomienda incorporar evidencias originales: notas de relevamiento, fotografías autorizadas, bocetos, capturas de prototipos, listas de pruebas ejecutadas y resultados observados.

## 3. Evidencias que conviene adjuntar

| Actividad | Evidencia recomendada | Estado |
|---|---|---|
| Interfaz gráfica | Capturas de login, menú, POS, inventario y panel estadístico | Completar con capturas reales |
| Lógica del POS | Captura de una venta de prueba y ticket digital | Completar con prueba real |
| Turnos de caja | Capturas de apertura, cierre y arqueo | Completar con pruebas reales |
| Seguridad por roles | Capturas de acceso con roles distintos y permisos observados | Completar con pruebas reales |
| Estadística | Captura de gráficos y reporte exportado | Completar con datos de prueba |
| Relevamiento | Cuestionario, notas o resumen de entrevista | Adjuntar evidencia original |
| Diseño visual | Bocetos o capturas del proceso de diseño | Adjuntar evidencia original |
| Pruebas | Casos ejecutados, fecha, resultado y observaciones | Completar después de ejecutar |

## 4. Declaración sobre autoría y trazabilidad

La tabla anterior relaciona los aportes declarados con el código existente. Para establecer la autoría individual de cada modificación se deben revisar los commits históricos, pull requests y revisiones de GitHub correspondientes al momento en que se realizó el trabajo. Los cambios documentales posteriores no deben presentarse como si fueran el desarrollo original de esos módulos.

**Integrante:** Ruben Bautista Calle  
**Cuenta GitHub:** `rubenbautista7749-hub`

