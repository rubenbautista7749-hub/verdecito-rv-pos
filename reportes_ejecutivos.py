from collections import defaultdict
from datetime import datetime, timedelta
import math
import os
from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls
from docx.shared import Inches, Pt, RGBColor
import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


DIAS_SEMANA = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]


def _separar_fecha_hora(valor_fecha):
    if isinstance(valor_fecha, datetime):
        dt = valor_fecha
    else:
        try:
            dt = datetime.strptime(str(valor_fecha)[:19], "%Y-%m-%d %H:%M:%S")
        except ValueError:
            return str(valor_fecha), "", ""
    return dt.strftime("%d/%m/%Y"), dt.strftime("%H:%M:%S"), DIAS_SEMANA[dt.weekday()]


def _calcular_comparativa_hoy_ayer(ventas):
    hoy = datetime.now().date()
    ayer = hoy - timedelta(days=1)

    res = {
        "hoy": {"tickets": 0, "ingresos": 0.0, "costo": 0.0, "ganancia": 0.0, "efectivo": 0.0, "qr": 0.0},
        "ayer": {"tickets": 0, "ingresos": 0.0, "costo": 0.0, "ganancia": 0.0, "efectivo": 0.0, "qr": 0.0},
    }
    for v in ventas:
        if v.get("estado", "COMPLETADA") == "ANULADA":
            continue
        f_val = v["fecha"]
        dt_fecha = f_val.date() if isinstance(f_val, datetime) else datetime.strptime(str(f_val)[:10], "%Y-%m-%d").date()
        clave = "hoy" if dt_fecha == hoy else ("ayer" if dt_fecha == ayer else None)
        if clave:
            res[clave]["tickets"] += 1
            res[clave]["ingresos"] += float(v["total"])
            res[clave]["costo"] += float(v.get("costo_total", 0.0))
            res[clave]["ganancia"] += float(v.get("ganancia", 0.0))
            if v.get("metodo_pago") == "QR":
                res[clave]["qr"] += float(v["total"])
            else:
                res[clave]["efectivo"] += float(v["total"])
    return res


def generar_reporte_excel_completo(
    db, ruta_salida, filtro_periodo="HOY_Y_AYER", etiqueta_periodo="Hoy y Ayer", usuario_generador="Administrador"
):
    ventas = db.obtener_ventas_rango(filtro_periodo=filtro_periodo)
    detalles = db.obtener_detalle_ventas_rango(filtro_periodo=filtro_periodo)
    productos = db.obtener_productos()
    turnos = db.obtener_historial_turnos(limite=25)
    mermas = db.obtener_mermas_recientes(limite=25)
    comp = _calcular_comparativa_hoy_ayer(ventas)

    wb = openpyxl.Workbook()

    # Estilos sobrios y profesionales
    fill_header = PatternFill("solid", fgColor="101726")
    fill_sub = PatternFill("solid", fgColor="1E293B")
    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_total = PatternFill("solid", fgColor="E2E8F0")
    fill_alerta = PatternFill("solid", fgColor="FEE2E2")

    font_title = Font(name="Calibri", size=14, bold=True, color="0F172A")
    font_subtitle = Font(name="Calibri", size=10, italic=True, color="475569")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_data = Font(name="Calibri", size=10, color="0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_alerta = Font(name="Calibri", size=10, bold=True, color="B91C1C")

    borde_fino = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1"),
    )

    def estilizar_rango(ws, fila_inicio, fila_fin, col_fin):
        for r in range(fila_inicio, fila_fin + 1):
            for c in range(1, col_fin + 1):
                celda = ws.cell(row=r, column=c)
                celda.border = borde_fino
                if r == fila_inicio:
                    celda.fill = fill_header
                    celda.font = font_header
                    celda.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                else:
                    celda.font = font_data
                    if (r - fila_inicio) % 2 == 0:
                        celda.fill = fill_zebra

    def autoajustar_columnas(ws):
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.row >= 4 and cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(42, max(12, max_len + 4))

    # ==================== HOJA 1: RESUMEN EJECUTIVO ====================
    ws1 = wb.active
    ws1.title = "Resumen_Ejecutivo"
    ws1["A1"] = f"REPORTE EJECUTIVO DE VENTAS Y RENTABILIDAD ({etiqueta_periodo.upper()})"
    ws1["A1"].font = font_title
    ws1["A2"] = (
        f"Licorería & Hoja de Coca 'El Patrón'  |  Emitido: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}  |  Por: {usuario_generador}"
    )
    ws1["A2"].font = font_subtitle

    ws1["A4"] = "1. COMPARATIVA FINANCIERA: AYER VS HOY"
    ws1["A4"].font = font_bold

    cab_comp = ["Indicador Comercial", "Ayer", "Hoy", "Variación (Hoy - Ayer)"]
    for idx, h in enumerate(cab_comp, start=1):
        ws1.cell(row=5, column=idx, value=h)

    filas_comp = [
        ("Cantidad de Tickets Emitidos", comp["ayer"]["tickets"], comp["hoy"]["tickets"], "=C6-B6", "#,##0"),
        ("Ingresos Brutos Totales (Bs)", comp["ayer"]["ingresos"], comp["hoy"]["ingresos"], "=C7-B7", "#,##0.00"),
        ("Costo de Mercadería Vendida (Bs)", comp["ayer"]["costo"], comp["hoy"]["costo"], "=C8-B8", "#,##0.00"),
        ("Utilidad / Ganancia Neta (Bs)", comp["ayer"]["ganancia"], comp["hoy"]["ganancia"], "=C9-B9", "#,##0.00"),
        ("Cobros en Efectivo (Bs)", comp["ayer"]["efectivo"], comp["hoy"]["efectivo"], "=C10-B10", "#,##0.00"),
        ("Cobros por Transferencia QR (Bs)", comp["ayer"]["qr"], comp["hoy"]["qr"], "=C11-B11", "#,##0.00"),
    ]
    for offset, (nombre_ind, val_ayer, val_hoy, formula_var, fmt) in enumerate(filas_comp, start=6):
        ws1.cell(row=offset, column=1, value=nombre_ind)
        c2 = ws1.cell(row=offset, column=2, value=val_ayer)
        c3 = ws1.cell(row=offset, column=3, value=val_hoy)
        c4 = ws1.cell(row=offset, column=4, value=formula_var)
        for c in (c2, c3, c4):
            c.number_format = fmt
            c.alignment = Alignment(horizontal="right")

    estilizar_rango(ws1, 5, 11, 4)

    # Resumen por Categoría en el período elegido
    ws1["A14"] = f"2. RENDIMIENTO POR CATEGORÍA ({etiqueta_periodo.upper()})"
    ws1["A14"].font = font_bold

    cat_totales = defaultdict(lambda: {"unidades": 0, "ingresos": 0.0, "ganancia": 0.0})
    for d in detalles:
        if d.get("estado", "COMPLETADA") != "ANULADA":
            cat_totales[d["categoria"]]["unidades"] += int(d["cantidad"])
            cat_totales[d["categoria"]]["ingresos"] += float(d["subtotal"])
            cat_totales[d["categoria"]]["ganancia"] += float(d["ganancia_item"])

    cab_cat = ["Categoría", "Unidades Vendidas", "Ingresos Brutos (Bs)", "Ganancia Neta (Bs)", "Margen (%)"]
    for idx, h in enumerate(cab_cat, start=1):
        ws1.cell(row=15, column=idx, value=h)

    fila_cat = 16
    for cat_nombre, vals in sorted(cat_totales.items(), key=lambda x: x[1]["ingresos"], reverse=True):
        ws1.cell(row=fila_cat, column=1, value=cat_nombre)
        c_u = ws1.cell(row=fila_cat, column=2, value=vals["unidades"])
        c_i = ws1.cell(row=fila_cat, column=3, value=vals["ingresos"])
        c_g = ws1.cell(row=fila_cat, column=4, value=vals["ganancia"])
        c_m = ws1.cell(row=fila_cat, column=5, value=f"=IF(C{fila_cat}>0, D{fila_cat}/C{fila_cat}, 0)")
        c_u.number_format = "#,##0"
        c_i.number_format = "#,##0.00"
        c_g.number_format = "#,##0.00"
        c_m.number_format = "0.0%"
        fila_cat += 1

    if fila_cat > 16:
        estilizar_rango(ws1, 15, fila_cat - 1, 5)
        chart = BarChart()
        chart.title = "Ingresos Brutos por Categoría (Bs)"
        chart.y_axis.title = "Bolivianos (Bs)"
        chart.x_axis.title = "Categoría"
        data_ref = Reference(ws1, min_col=3, min_row=15, max_row=fila_cat - 1)
        cats_ref = Reference(ws1, min_col=1, min_row=16, max_row=fila_cat - 1)
        chart.add_data(data_ref, titles_from_data=True)
        chart.set_categories(cats_ref)
        chart.legend = None
        chart.width = 16
        chart.height = 9
        ws1.add_chart(chart, "G4")

    autoajustar_columnas(ws1)

    # ==================== HOJA 2: VENTAS POR TICKET (FECHA Y HORA EXACTA) ====================
    ws2 = wb.create_sheet("Ventas_Por_Ticket")
    ws2["A1"] = f"REGISTRO CRONOLÓGICO DE VENTAS ({etiqueta_periodo.upper()})"
    ws2["A1"].font = font_title
    ws2["A2"] = "Incluye fecha exacta, hora exacta, día de semana, cliente, operador, método de pago y utilidad."
    ws2["A2"].font = font_subtitle

    headers_v = [
        "Ticket #",
        "Fecha",
        "Hora Exacta",
        "Día Semana",
        "Cliente",
        "Cajero / Operador",
        "Método Pago",
        "Referencia / Detalle",
        "Cant. Items",
        "Costo Total (Bs)",
        "Venta Total (Bs)",
        "Ganancia Neta (Bs)",
        "Margen (%)",
        "Estado",
    ]
    for idx, h in enumerate(headers_v, start=1):
        ws2.cell(row=4, column=idx, value=h)

    fila_v = 5
    for v in ventas:
        fecha_str, hora_str, dia_sem = _separar_fecha_hora(v["fecha"])
        estado = v.get("estado", "COMPLETADA")
        ref = v.get("motivo_anulacion") if estado == "ANULADA" else (v.get("referencia_pago") or "—")
        ws2.cell(row=fila_v, column=1, value=f"#{v['id']:04d}").alignment = Alignment(horizontal="center")
        ws2.cell(row=fila_v, column=2, value=fecha_str).alignment = Alignment(horizontal="center")
        ws2.cell(row=fila_v, column=3, value=hora_str).alignment = Alignment(horizontal="center")
        ws2.cell(row=fila_v, column=4, value=dia_sem).alignment = Alignment(horizontal="center")
        ws2.cell(row=fila_v, column=5, value=v.get("cliente_nombre", "Cliente General"))
        ws2.cell(row=fila_v, column=6, value=v["vendedor"])
        ws2.cell(row=fila_v, column=7, value=v.get("metodo_pago", "EFECTIVO")).alignment = Alignment(horizontal="center")
        ws2.cell(row=fila_v, column=8, value=ref)
        ws2.cell(row=fila_v, column=9, value=int(v["items"])).number_format = "#,##0"

        c_costo = ws2.cell(row=fila_v, column=10, value=float(v.get("costo_total", 0.0)))
        c_total = ws2.cell(row=fila_v, column=11, value=float(v["total"]))
        c_gan = ws2.cell(row=fila_v, column=12, value=float(v.get("ganancia", 0.0)))
        c_mar = ws2.cell(row=fila_v, column=13, value=f"=IF(K{fila_v}>0, L{fila_v}/K{fila_v}, 0)")
        ws2.cell(row=fila_v, column=14, value=estado).alignment = Alignment(horizontal="center")

        for c in (c_costo, c_total, c_gan):
            c.number_format = "#,##0.00"
        c_mar.number_format = "0.0%"
        fila_v += 1

    if fila_v > 5:
        estilizar_rango(ws2, 4, fila_v - 1, 14)
        # Fila de totales con fórmulas SUMIFS (ignorando anuladas)
        ws2.cell(row=fila_v, column=8, value="TOTAL VENTAS VÁLIDAS:").font = font_bold
        for col_idx, col_let in [(9, "I"), (10, "J"), (11, "K"), (12, "L")]:
            celda_sum = ws2.cell(
                row=fila_v,
                column=col_idx,
                value=f'=SUMIFS({col_let}5:{col_let}{fila_v-1}, N5:N{fila_v-1}, "COMPLETADA")',
            )
            celda_sum.font = font_bold
            celda_sum.fill = fill_total
            celda_sum.border = borde_fino
            celda_sum.number_format = "#,##0" if col_idx == 9 else "#,##0.00"

    ws2.freeze_panes = "A5"
    autoajustar_columnas(ws2)

    # ==================== HOJA 3: DETALLE PRODUCTO POR PRODUCTO ====================
    ws3 = wb.create_sheet("Detalle_Productos_Vendidos")
    ws3["A1"] = f"DETALLE LINEAL DE PRODUCTOS VENDIDOS ({etiqueta_periodo.upper()})"
    ws3["A1"].font = font_title

    headers_d = [
        "Ticket #",
        "Fecha",
        "Hora",
        "Cliente",
        "Código",
        "Producto",
        "Categoría",
        "Cantidad",
        "Costo Unit. (Bs)",
        "Precio Venta (Bs)",
        "Subtotal (Bs)",
        "Ganancia Item (Bs)",
        "Estado Venta",
    ]
    for idx, h in enumerate(headers_d, start=1):
        ws3.cell(row=4, column=idx, value=h)

    fila_d = 5
    for d in detalles:
        fecha_str, hora_str, _ = _separar_fecha_hora(d["fecha"])
        ws3.cell(row=fila_d, column=1, value=f"#{d['venta_id']:04d}").alignment = Alignment(horizontal="center")
        ws3.cell(row=fila_d, column=2, value=fecha_str).alignment = Alignment(horizontal="center")
        ws3.cell(row=fila_d, column=3, value=hora_str).alignment = Alignment(horizontal="center")
        ws3.cell(row=fila_d, column=4, value=d.get("cliente_nombre", "Cliente General"))
        ws3.cell(row=fila_d, column=5, value=d["codigo_producto"]).alignment = Alignment(horizontal="center")
        ws3.cell(row=fila_d, column=6, value=d["nombre_producto"])
        ws3.cell(row=fila_d, column=7, value=d["categoria"])
        ws3.cell(row=fila_d, column=8, value=int(d["cantidad"])).number_format = "#,##0"
        for col_i, val_num in [
            (9, float(d["costo_unitario"])),
            (10, float(d["precio_unitario"])),
            (11, float(d["subtotal"])),
            (12, float(d["ganancia_item"])),
        ]:
            c = ws3.cell(row=fila_d, column=col_i, value=val_num)
            c.number_format = "#,##0.00"
        ws3.cell(row=fila_d, column=13, value=d.get("estado", "COMPLETADA")).alignment = Alignment(horizontal="center")
        fila_d += 1

    if fila_d > 5:
        estilizar_rango(ws3, 4, fila_d - 1, 13)
    ws3.freeze_panes = "A5"
    autoajustar_columnas(ws3)

    # ==================== HOJA 4: INVENTARIO Y MERMAS ====================
    ws4 = wb.create_sheet("Inventario_Y_Mermas")
    ws4["A1"] = "ESTADO ACTUAL DE INVENTARIO Y CONTROL DE MERMAS"
    ws4["A1"].font = font_title

    headers_inv = [
        "Código",
        "Producto",
        "Categoría",
        "Costo Unit. (Bs)",
        "Precio Venta (Bs)",
        "Stock Actual",
        "Capital Invertido (Bs)",
        "Valor Venta Stock (Bs)",
        "Estado Stock",
    ]
    for idx, h in enumerate(headers_inv, start=1):
        ws4.cell(row=4, column=idx, value=h)

    fila_i = 5
    for p in productos:
        bajo = p["stock"] <= 5
        ws4.cell(row=fila_i, column=1, value=p["codigo"]).alignment = Alignment(horizontal="center")
        ws4.cell(row=fila_i, column=2, value=p["nombre"])
        ws4.cell(row=fila_i, column=3, value=p["categoria"])
        ws4.cell(row=fila_i, column=4, value=float(p["costo"])).number_format = "#,##0.00"
        ws4.cell(row=fila_i, column=5, value=float(p["precio"])).number_format = "#,##0.00"
        ws4.cell(row=fila_i, column=6, value=int(p["stock"])).number_format = "#,##0"
        ws4.cell(row=fila_i, column=7, value=f"=D{fila_i}*F{fila_i}").number_format = "#,##0.00"
        ws4.cell(row=fila_i, column=8, value=f"=E{fila_i}*F{fila_i}").number_format = "#,##0.00"
        c_est = ws4.cell(row=fila_i, column=9, value="REPONER URGENTE" if bajo else "OK")
        c_est.alignment = Alignment(horizontal="center")
        fila_i += 1

    if fila_i > 5:
        estilizar_rango(ws4, 4, fila_i - 1, 9)
        for r in range(5, fila_i):
            if ws4.cell(row=r, column=9).value == "REPONER URGENTE":
                ws4.cell(row=r, column=9).fill = fill_alerta
                ws4.cell(row=r, column=9).font = font_alerta

    # Tabla de mermas debajo del inventario
    fila_m_ini = fila_i + 2
    ws4.cell(row=fila_m_ini, column=1, value="HISTORIAL DE MERMAS / ROTURAS REGISTRADAS").font = font_bold
    headers_m = ["Fecha", "Hora", "Código", "Producto", "Cant. Perdida", "Costo Perdido (Bs)", "Motivo", "Responsable"]
    for idx, h in enumerate(headers_m, start=1):
        ws4.cell(row=fila_m_ini + 1, column=idx, value=h)
    fila_m = fila_m_ini + 2
    for m in mermas:
        f_m, h_m, _ = _separar_fecha_hora(m["fecha"])
        ws4.cell(row=fila_m, column=1, value=f_m)
        ws4.cell(row=fila_m, column=2, value=h_m)
        ws4.cell(row=fila_m, column=3, value=m["codigo_producto"])
        ws4.cell(row=fila_m, column=4, value=m["nombre_producto"])
        ws4.cell(row=fila_m, column=5, value=int(m["cantidad"]))
        ws4.cell(row=fila_m, column=6, value=float(m["costo_perdido"])).number_format = "#,##0.00"
        ws4.cell(row=fila_m, column=7, value=m["motivo"])
        ws4.cell(row=fila_m, column=8, value=m["usuario"])
        fila_m += 1
    if fila_m > fila_m_ini + 2:
        estilizar_rango(ws4, fila_m_ini + 1, fila_m - 1, 8)

    autoajustar_columnas(ws4)

    # ==================== HOJA 5: ARQUEOS DE CAJA ====================
    ws5 = wb.create_sheet("Arqueos_De_Caja")
    ws5["A1"] = "AUDITORÍA DE TURNOS Y ARQUEOS DE CAJA"
    ws5["A1"].font = font_title

    headers_t = [
        "Turno #",
        "Operador",
        "Apertura",
        "Cierre",
        "Fondo Inicial (Bs)",
        "Ventas Efectivo (Bs)",
        "Ventas QR (Bs)",
        "Efectivo Esperado (Bs)",
        "Efectivo Contado (Bs)",
        "Diferencia (Bs)",
        "Observaciones",
        "Estado",
    ]
    for idx, h in enumerate(headers_t, start=1):
        ws5.cell(row=4, column=idx, value=h)

    fila_t = 5
    for t in turnos:
        f_ap, h_ap, _ = _separar_fecha_hora(t["fecha_apertura"])
        f_ci, h_ci, _ = _separar_fecha_hora(t["fecha_cierre"])
        ws5.cell(row=fila_t, column=1, value=f"#{t['id']:03d}").alignment = Alignment(horizontal="center")
        ws5.cell(row=fila_t, column=2, value=t["usuario_nombre"])
        ws5.cell(row=fila_t, column=3, value=f"{f_ap} {h_ap}".strip())
        ws5.cell(row=fila_t, column=4, value=f"{f_ci} {h_ci}".strip() or "EN CURSO")
        for col_i, k in [
            (5, "monto_inicial"),
            (6, "ventas_efectivo"),
            (7, "ventas_qr"),
            (8, "efectivo_esperado"),
            (9, "efectivo_declarado"),
            (10, "diferencia"),
        ]:
            c = ws5.cell(row=fila_t, column=col_i, value=float(t[k]))
            c.number_format = "#,##0.00"
        ws5.cell(row=fila_t, column=11, value=t.get("observaciones") or "—")
        ws5.cell(row=fila_t, column=12, value=t["estado"]).alignment = Alignment(horizontal="center")
        fila_t += 1

    if fila_t > 5:
        estilizar_rango(ws5, 4, fila_t - 1, 12)
    autoajustar_columnas(ws5)

    wb.save(ruta_salida)


def _estilizar_tabla_word(tabla, color_cabecera="101726"):
    tabla.alignment = WD_TABLE_ALIGNMENT.CENTER
    for idx_fila, fila in enumerate(tabla.rows):
        for celda in fila.cells:
            tcPr = celda._tc.get_or_add_tcPr()
            borders = parse_xml(
                f'<w:tcBorders {nsdecls("w")}>'
                '<w:top w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:left w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                '<w:right w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
                "</w:tcBorders>"
            )
            tcPr.append(borders)
            if idx_fila == 0:
                shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{color_cabecera}"/>')
                tcPr.append(shading)
                for p in celda.paragraphs:
                    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    for run in p.runs:
                        run.bold = True
                        run.font.color.rgb = RGBColor(255, 255, 255)
                        run.font.size = Pt(8.5)
            else:
                if idx_fila % 2 == 0:
                    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="F8FAFC"/>')
                    tcPr.append(shading)
                for p in celda.paragraphs:
                    for run in p.runs:
                        run.font.size = Pt(8.5)


def generar_reporte_word_completo(
    db, ruta_salida, filtro_periodo="HOY_Y_AYER", etiqueta_periodo="Hoy y Ayer", usuario_generador="Administrador"
):
    ventas = db.obtener_ventas_rango(filtro_periodo=filtro_periodo)
    detalles = db.obtener_detalle_ventas_rango(filtro_periodo=filtro_periodo)
    productos = db.obtener_productos()
    turnos = db.obtener_historial_turnos(limite=10)
    comp = _calcular_comparativa_hoy_ayer(ventas)

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(0.6)
        section.bottom_margin = Inches(0.6)
        section.left_margin = Inches(0.65)
        section.right_margin = Inches(0.65)

    # Encabezado formal
    titulo = doc.add_heading("INFORME GERENCIAL DE OPERACIONES, VENTAS Y CAJA", level=1)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    p_meta = doc.add_paragraph()
    p_meta.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r_emp = p_meta.add_run("LICORERÍA & HOJA DE COCA 'EL PATRÓN' • SISTEMA NEXUS POS (SQL SERVER)\n")
    r_emp.bold = True
    r_emp.font.size = Pt(10)
    p_meta.add_run(
        f"Período Analizado: {etiqueta_periodo.upper()}   |   "
        f"Fecha y Hora de Emisión: {datetime.now().strftime('%d/%m/%Y %H:%M:%S')}   |   "
        f"Emitido por: {usuario_generador}"
    ).font.size = Pt(9)

    # Sección 1: Comparativa Ayer vs Hoy
    doc.add_heading("1. Resumen Comparativo: Ayer vs. Hoy", level=2)
    t_comp = doc.add_table(rows=1, cols=4)
    for i, h in enumerate(["Indicador Financiero", "Ayer", "Hoy", "Diferencia (Hoy - Ayer)"]):
        t_comp.rows[0].cells[i].text = h

    filas_c = [
        ("Tickets Emitidos", str(comp["ayer"]["tickets"]), str(comp["hoy"]["tickets"]), f"{comp['hoy']['tickets'] - comp['ayer']['tickets']:+d}"),
        ("Ingresos Brutos (Bs)", f"Bs {comp['ayer']['ingresos']:.2f}", f"Bs {comp['hoy']['ingresos']:.2f}", f"Bs {comp['hoy']['ingresos'] - comp['ayer']['ingresos']:+.2f}"),
        ("Costo Mercadería (Bs)", f"Bs {comp['ayer']['costo']:.2f}", f"Bs {comp['hoy']['costo']:.2f}", f"Bs {comp['hoy']['costo'] - comp['ayer']['costo']:+.2f}"),
        ("Ganancia Neta Real (Bs)", f"Bs {comp['ayer']['ganancia']:.2f}", f"Bs {comp['hoy']['ganancia']:.2f}", f"Bs {comp['hoy']['ganancia'] - comp['ayer']['ganancia']:+.2f}"),
        ("Cobros en Efectivo (Bs)", f"Bs {comp['ayer']['efectivo']:.2f}", f"Bs {comp['hoy']['efectivo']:.2f}", f"Bs {comp['hoy']['efectivo'] - comp['ayer']['efectivo']:+.2f}"),
        ("Cobros por QR (Bs)", f"Bs {comp['ayer']['qr']:.2f}", f"Bs {comp['hoy']['qr']:.2f}", f"Bs {comp['hoy']['qr'] - comp['ayer']['qr']:+.2f}"),
    ]
    for a, b, c, d in filas_c:
        row = t_comp.add_row().cells
        row[0].text = a
        row[1].text = b
        row[2].text = c
        row[3].text = d
    _estilizar_tabla_word(t_comp)

    # Sección 2: Detalle Cronológico de Ventas (Fecha y Hora Exacta)
    doc.add_heading(f"2. Registro Cronológico de Ventas ({etiqueta_periodo})", level=2)
    t_ventas = doc.add_table(rows=1, cols=8)
    for i, h in enumerate(["Ticket", "Fecha", "Hora", "Cliente", "Cajero", "Método", "Total (Bs)", "Ganancia"]):
        t_ventas.rows[0].cells[i].text = h

    validas = [v for v in ventas if v.get("estado", "COMPLETADA") != "ANULADA"]
    for v in ventas:
        f_s, h_s, _ = _separar_fecha_hora(v["fecha"])
        est = v.get("estado", "COMPLETADA")
        row = t_ventas.add_row().cells
        row[0].text = f"#{v['id']:04d}"
        row[1].text = f_s
        row[2].text = h_s
        row[3].text = v.get("cliente_nombre", "Cliente General")
        row[4].text = v["vendedor"]
        row[5].text = v.get("metodo_pago", "EFECTIVO") if est != "ANULADA" else "ANULADA"
        row[6].text = f"{v['total']:.2f}"
        row[7].text = f"{v.get('ganancia', 0.0):.2f}"
    _estilizar_tabla_word(t_ventas)

    p_tot = doc.add_paragraph()
    p_tot.add_run(
        f"\nConsolidado del Período ({len(validas)} ventas válidas):   "
        f"Ingresos Brutos = Bs {sum(v['total'] for v in validas):.2f}   |   "
        f"Utilidad Neta = Bs {sum(v.get('ganancia', 0.0) for v in validas):.2f}"
    ).bold = True

    # Sección 3: Desglose de Productos Vendidos
    doc.add_heading("3. Desglose de Productos Vendidos en el Período", level=2)
    t_det = doc.add_table(rows=1, cols=6)
    for i, h in enumerate(["Ticket", "Fecha y Hora", "Producto", "Cant.", "P. Unit (Bs)", "Subtotal (Bs)"]):
        t_det.rows[0].cells[i].text = h

    for d in detalles:
        if d.get("estado", "COMPLETADA") == "ANULADA":
            continue
        f_s, h_s, _ = _separar_fecha_hora(d["fecha"])
        row = t_det.add_row().cells
        row[0].text = f"#{d['venta_id']:04d}"
        row[1].text = f"{f_s} {h_s}"
        row[2].text = d["nombre_producto"]
        row[3].text = str(d["cantidad"])
        row[4].text = f"{d['precio_unitario']:.2f}"
        row[5].text = f"{d['subtotal']:.2f}"
    _estilizar_tabla_word(t_det)

    # Sección 4: Alertas de Stock Bajo y Arqueos de Caja
    doc.add_heading("4. Alertas de Reposición de Inventario (Stock ≤ 5) y Arqueos de Caja", level=2)
    bajos = [p for p in productos if p["stock"] <= 5]
    if bajos:
        for b in bajos:
            doc.add_paragraph(
                f"• [ALERTA STOCK] {b['codigo']} - {b['nombre']}: quedan {b['stock']} unidades.",
                style="List Bullet",
            )
    else:
        doc.add_paragraph("• Todo el inventario cuenta con stock saludable (> 5 unidades).")

    if turnos:
        t_turnos = doc.add_table(rows=1, cols=6)
        for i, h in enumerate(["Turno", "Operador", "Apertura", "Cierre", "Esperado (Bs)", "Diferencia"]):
            t_turnos.rows[0].cells[i].text = h
        for t in turnos[:5]:
            f_ap, h_ap, _ = _separar_fecha_hora(t["fecha_apertura"])
            f_ci, h_ci, _ = _separar_fecha_hora(t["fecha_cierre"])
            row = t_turnos.add_row().cells
            row[0].text = f"#{t['id']:03d}"
            row[1].text = t["usuario_nombre"]
            row[2].text = f"{f_ap} {h_ap}"
            row[3].text = f"{f_ci} {h_ci}".strip() or "ABIERTO"
            row[4].text = f"{float(t['efectivo_esperado']):.2f}"
            row[5].text = f"{float(t['diferencia']):+.2f}"
        _estilizar_tabla_word(t_turnos)

    # Pie de firma
    p_firma = doc.add_paragraph("\n\n_________________________________________\nFirma del Administrador / Responsable de Caja")
    p_firma.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.save(ruta_salida)