#Base de datos sql server desarrollado por jose villa gutierrez 
from collections import Counter
from datetime import datetime
import hashlib
import math
import os
import random
import shutil
import zipfile
import pyodbc
from config import BASE_DATOS, SERVIDOR_SQL

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
IMG_DIR = os.path.join(BASE_DIR, "imagenes_productos")
PERFILES_DIR = os.path.join(BASE_DIR, "imagenes_perfiles")
QR_DIR = os.path.join(BASE_DIR, "imagenes_qr")
EXPORT_DIR = os.path.join(BASE_DIR, "reportes_exportados")
TICKETS_DIR = os.path.join(EXPORT_DIR, "tickets")
BACKUPS_DIR = os.path.join(BASE_DIR, "backups")


def hash_password(texto):
    """Genera un hash SHA-256 respetando mayúsculas y minúsculas exactas de la clave."""
    if not texto:
        return ""
    if len(texto) == 64 and all(c in "0123456789abcdef" for c in texto.lower()):
        return texto.lower()
    return hashlib.sha256(texto.encode("utf-8")).hexdigest()


def formatear_fecha_ui(valor_fecha):
    if not valor_fecha:
        return ""
    if isinstance(valor_fecha, datetime):
        return valor_fecha.strftime("%d/%m/%Y %H:%M:%S")
    try:
        dt = datetime.strptime(str(valor_fecha)[:19], "%Y-%m-%d %H:%M:%S")
        return dt.strftime("%d/%m/%Y %H:%M:%S")
    except ValueError:
        return str(valor_fecha)


USUARIOS_INICIALES = [
    ("rubenbautista@gmail.com", "ruben123", "DUEÑO", "Rubén Bautista", "", "", 1),
    ("trabajador@licoreria.com", "ventas123", "TRABAJADOR", "Cajero / Trabajador", "", "", 1),
]

PRODUCTOS_INICIALES = [
    ("CN01", "Coca Normal Yungueña (1/4 lb)", "Coca Normal", 10.00, 15.00, 40, ""),
    ("CN02", "Coca Normal Seleccionada (1/2 lb)", "Coca Normal", 19.00, 28.00, 25, ""),
    ("CN03", "Coca Chapareña Tradicional (1/4 lb)", "Coca Normal", 8.00, 12.00, 35, ""),
    ("CM01", "Coca Machucada Sabor Menta", "Coca Machucada", 12.00, 20.00, 30, ""),
    ("CM02", "Coca Machucada Sabor Maracuyá", "Coca Machucada", 12.00, 20.00, 28, ""),
    ("CM03", "Coca Machucada Sabor Chicle", "Coca Machucada", 12.00, 20.00, 22, ""),
    ("CM04", "Coca Machucada Sabor Café", "Coca Machucada", 13.50, 22.00, 20, ""),
    ("CM05", "Coca Machucada Dulce / Stevia", "Coca Machucada", 12.00, 20.00, 25, ""),
    ("AL01", "Singani Casa Real Etiqueta Negra 750ml", "Con Alcohol", 58.00, 75.00, 18, ""),
    ("AL02", "Fernet Branca 750ml", "Con Alcohol", 76.00, 95.00, 15, ""),
    ("AL03", "Cerveza Paceña Lata 355ml (Pack x6)", "Con Alcohol", 43.00, 54.00, 24, ""),
    ("AL04", "Ron Havana Club Añejo 750ml", "Con Alcohol", 88.00, 110.00, 10, ""),
    ("AL05", "Vino Tinto Campos de Solana 750ml", "Con Alcohol", 49.00, 65.00, 14, ""),
    ("SA01", "Coca-Cola 2 Litros", "Sin Alcohol y Extras", 9.50, 13.00, 45, ""),
    ("SA02", "Sprite 2 Litros", "Sin Alcohol y Extras", 9.50, 13.00, 30, ""),
    ("SA03", "Agua Mineral Vital 2 Litros", "Sin Alcohol y Extras", 5.00, 8.00, 35, ""),
    ("SA04", "Energizante Red Bull 250ml", "Sin Alcohol y Extras", 10.50, 15.00, 40, ""),
    ("SA05", "Bicarbonato / Lejía Especial", "Sin Alcohol y Extras", 1.20, 3.00, 60, ""),
    ("SA06", "Bolsa de Hielo 3 Kg", "Sin Alcohol y Extras", 5.00, 10.00, 20, ""),
]


class BaseDatos:
    def __init__(self):
        self.img_dir = IMG_DIR
        self.perfiles_dir = PERFILES_DIR
        self.qr_dir = QR_DIR
        self.backups_dir = BACKUPS_DIR
        os.makedirs(self.img_dir, exist_ok=True)
        os.makedirs(self.perfiles_dir, exist_ok=True)
        os.makedirs(self.qr_dir, exist_ok=True)
        os.makedirs(self.backups_dir, exist_ok=True)
        os.makedirs(EXPORT_DIR, exist_ok=True)
        os.makedirs(TICKETS_DIR, exist_ok=True)

        self.driver = self._detectar_driver_sql()
        self.conn_str = (
            f"DRIVER={self.driver};"
            f"SERVER={SERVIDOR_SQL};"
            f"DATABASE={BASE_DATOS};"
            f"Trusted_Connection=yes;"
            f"TrustServerCertificate=yes;"
        )
        self.inicializar()

    def _detectar_driver_sql(self):
        drivers = pyodbc.drivers()
        for preferido in [
            "ODBC Driver 18 for SQL Server",
            "ODBC Driver 17 for SQL Server",
            "SQL Server Native Client 11.0",
            "SQL Server",
        ]:
            if preferido in drivers:
                return f"{{{preferido}}}"
        return "{ODBC Driver 17 for SQL Server}"

    def conectar(self):
        return pyodbc.connect(self.conn_str)

    def _filas_a_dicts(self, cursor):
        columnas = [col[0] for col in cursor.description]
        return [dict(zip(columnas, fila)) for fila in cursor.fetchall()]

    def _fila_a_dict(self, cursor):
        fila = cursor.fetchone()
        if not fila:
            return None
        columnas = [col[0] for col in cursor.description]
        return dict(zip(columnas, fila))

    def inicializar(self):
        with self.conectar() as conn:
            cur = conn.cursor()
            for correo, pwd, rol, nombre, tel, foto, activo in USUARIOS_INICIALES:
                cur.execute("SELECT COUNT(*) FROM usuarios WHERE LOWER(correo) = LOWER(?)", (correo,))
                if cur.fetchone()[0] == 0:
                    cur.execute(
                        """
                        INSERT INTO usuarios (correo, password, rol, nombre, telefono, foto, activo)
                        VALUES (?, ?, ?, ?, ?, ?, ?)
                        """,
                        (correo, hash_password(pwd), rol, nombre, tel, foto, activo),
                    )

            cur.execute("SELECT COUNT(*) FROM productos")
            if cur.fetchone()[0] == 0:
                cur.executemany(
                    """
                    INSERT INTO productos (codigo, nombre, categoria, costo, precio, stock, imagen)
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    PRODUCTOS_INICIALES,
                )

            # Asegurar cliente por defecto si existe la tabla clientes
            cur.execute("SELECT COUNT(*) FROM INFORMATION_SCHEMA.TABLES WHERE TABLE_NAME = 'clientes'")
            if cur.fetchone()[0] > 0:
                cur.execute("SELECT COUNT(*) FROM clientes WHERE ci_nit = '0'")
                if cur.fetchone()[0] == 0:
                    cur.execute(
                        "INSERT INTO clientes (ci_nit, nombre, telefono, correo) VALUES ('0', 'Cliente General (Mostrador)', '', '')"
                    )
            conn.commit()

    # --- CLIENTES ---
    def obtener_clientes(self, busqueda=""):
        query = "SELECT id, ci_nit, nombre, ISNULL(telefono, '') AS telefono, ISNULL(correo, '') AS correo, fecha_registro FROM clientes WHERE 1=1"
        params = []
        if busqueda:
            query += " AND (LOWER(nombre) LIKE ? OR LOWER(ci_nit) LIKE ? OR LOWER(telefono) LIKE ?)"
            patron = f"%{busqueda.lower()}%"
            params.extend([patron, patron, patron])
        query += " ORDER BY id ASC"
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(query, params)
            return self._filas_a_dicts(cur)

    def registrar_cliente(self, ci_nit, nombre, telefono="", correo=""):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO clientes (ci_nit, nombre, telefono, correo, fecha_registro)
                OUTPUT INSERTED.id
                VALUES (?, ?, ?, ?, GETDATE())
                """,
                (ci_nit.strip(), nombre.strip(), telefono.strip(), correo.strip()),
            )
            nuevo_id = int(cur.fetchone()[0])
            conn.commit()
            return nuevo_id

    def actualizar_cliente(self, cliente_id, ci_nit, nombre, telefono, correo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE clientes
                SET ci_nit = ?, nombre = ?, telefono = ?, correo = ?
                WHERE id = ?
                """,
                (ci_nit.strip(), nombre.strip(), telefono.strip(), correo.strip(), cliente_id),
            )
            conn.commit()

    def eliminar_cliente(self, cliente_id):
        if cliente_id == 1:
            raise ValueError("No se puede eliminar el cliente general por defecto.")
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM clientes WHERE id = ?", (cliente_id,))
            conn.commit()

    def obtener_config(self, clave, default=""):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("SELECT valor FROM configuracion WHERE clave = ?", (clave,))
            fila = cur.fetchone()
            return fila[0] if fila else default

    def guardar_config(self, clave, valor):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                MERGE configuracion AS target
                USING (SELECT ? AS clave, ? AS valor) AS source
                ON target.clave = source.clave
                WHEN MATCHED THEN UPDATE SET valor = source.valor
                WHEN NOT MATCHED THEN INSERT (clave, valor) VALUES (source.clave, source.valor);
                """,
                (clave, valor),
            )
            conn.commit()

    # --- TURNOS / ARQUEO DE CAJA ---
    def obtener_turno_abierto(self):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("SELECT TOP 1 * FROM turnos_caja WHERE estado = 'ABIERTO' ORDER BY id DESC")
            return self._fila_a_dict(cur)

    def abrir_turno_caja(self, usuario_id, usuario_nombre, monto_inicial):
        if self.obtener_turno_abierto():
            raise ValueError("Ya existe un turno de caja abierto.")
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO turnos_caja (usuario_id, usuario_nombre, fecha_apertura, monto_inicial, estado)
                OUTPUT INSERTED.id
                VALUES (?, ?, GETDATE(), ?, 'ABIERTO')
                """,
                (usuario_id, usuario_nombre, monto_inicial),
            )
            turno_id = int(cur.fetchone()[0])
            conn.commit()
            return turno_id

    def calcular_totales_turno(self, turno_id):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT
                    ISNULL(SUM(CASE WHEN ISNULL(metodo_pago, 'EFECTIVO') <> 'QR' THEN total ELSE 0 END), 0) AS efectivo,
                    ISNULL(SUM(CASE WHEN ISNULL(metodo_pago, 'EFECTIVO') = 'QR' THEN total ELSE 0 END), 0) AS qr,
                    COUNT(*) AS num_ventas
                FROM ventas
                WHERE turno_id = ? AND ISNULL(estado, 'COMPLETADA') = 'COMPLETADA'
                """,
                (turno_id,),
            )
            fila = cur.fetchone()
            return {
                "efectivo": float(fila[0]),
                "qr": float(fila[1]),
                "num_ventas": int(fila[2]),
            }

    def cerrar_turno_caja(self, turno_id, efectivo_declarado, observaciones=""):
        turno = self.obtener_turno_abierto()
        if not turno or turno["id"] != turno_id:
            raise ValueError("El turno indicado no está abierto.")
        totales = self.calcular_totales_turno(turno_id)
        efectivo_esperado = float(turno["monto_inicial"]) + totales["efectivo"]
        diferencia = efectivo_declarado - efectivo_esperado
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE turnos_caja
                SET fecha_cierre = GETDATE(), ventas_efectivo = ?, ventas_qr = ?,
                    efectivo_esperado = ?, efectivo_declarado = ?, diferencia = ?,
                    observaciones = ?, estado = 'CERRADO'
                WHERE id = ?
                """,
                (
                    totales["efectivo"],
                    totales["qr"],
                    efectivo_esperado,
                    efectivo_declarado,
                    diferencia,
                    observaciones,
                    turno_id,
                ),
            )
            conn.commit()
        return {
            "monto_inicial": float(turno["monto_inicial"]),
            "ventas_efectivo": totales["efectivo"],
            "ventas_qr": totales["qr"],
            "efectivo_esperado": efectivo_esperado,
            "efectivo_declarado": efectivo_declarado,
            "diferencia": diferencia,
        }

    def obtener_historial_turnos(self, limite=15):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(f"SELECT TOP ({int(limite)}) * FROM turnos_caja ORDER BY id DESC")
            return self._filas_a_dicts(cur)

    # --- CRUD MÉTODOS QR ---
    def obtener_qrs(self, solo_activos=False):
        query = "SELECT id, titulo, banco, titular, imagen, CAST(activo AS INT) AS activo FROM metodos_qr"
        if solo_activos:
            query += " WHERE activo = 1"
        query += " ORDER BY id DESC"
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(query)
            return self._filas_a_dicts(cur)

    def obtener_qr_por_id(self, qr_id):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT id, titulo, banco, titular, imagen, CAST(activo AS INT) AS activo FROM metodos_qr WHERE id = ?",
                (qr_id,),
            )
            return self._fila_a_dict(cur)

    def insertar_qr(self, titulo, banco, titular, imagen, activo=1):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO metodos_qr (titulo, banco, titular, imagen, activo) VALUES (?, ?, ?, ?, ?)",
                (titulo, banco, titular, imagen, activo),
            )
            conn.commit()

    def actualizar_qr(self, qr_id, titulo, banco, titular, imagen, activo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE metodos_qr
                SET titulo = ?, banco = ?, titular = ?, imagen = ?, activo = ?
                WHERE id = ?
                """,
                (titulo, banco, titular, imagen, activo, qr_id),
            )
            conn.commit()

    def eliminar_qr(self, qr_id):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM metodos_qr WHERE id = ?", (qr_id,))
            conn.commit()

    def copiar_imagen_qr(self, ruta_origen):
        if not ruta_origen or not os.path.exists(ruta_origen):
            return ""
        ext = os.path.splitext(ruta_origen)[1].lower()
        if ext not in [".png", ".jpg", ".jpeg", ".webp", ".bmp"]:
            ext = ".png"
        nombre_archivo = f"qr_{int(datetime.now().timestamp())}_{random.randint(100, 999)}{ext}"
        destino = os.path.join(self.qr_dir, nombre_archivo)
        shutil.copy2(ruta_origen, destino)
        return os.path.join("imagenes_qr", nombre_archivo)

    # --- USUARIOS ---
    def validar_usuario(self, correo, password):
        pwd_hash = hash_password(password)
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, correo, rol, nombre, ISNULL(telefono, '') AS telefono,
                       ISNULL(foto, '') AS foto, CAST(ISNULL(activo, 1) AS INT) AS activo
                FROM usuarios
                WHERE LOWER(correo) = LOWER(?) AND password = ?
                """,
                (correo, pwd_hash),
            )
            user = self._fila_a_dict(cur)
            if not user:
                return None, "Correo o contraseña incorrectos (verifica mayúsculas/minúsculas de tu clave)."
            if not user["activo"]:
                return None, "Tu cuenta ha sido suspendida por el administrador."
            return user, ""

    def obtener_todos_usuarios(self):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, correo, rol, nombre, ISNULL(telefono, '') AS telefono,
                       CAST(ISNULL(activo, 1) AS INT) AS activo
                FROM usuarios
                ORDER BY id ASC
                """
            )
            return self._filas_a_dicts(cur)

    def crear_usuario(self, nombre, correo, telefono, password, rol="TRABAJADOR", activo=1):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO usuarios (correo, password, rol, nombre, telefono, foto, activo)
                VALUES (?, ?, ?, ?, ?, '', ?)
                """,
                (correo, hash_password(password), rol, nombre, telefono, activo),
            )
            conn.commit()

    def cambiar_estado_usuario(self, user_id, activo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE usuarios SET activo = ? WHERE id = ?", (activo, user_id))
            conn.commit()

    def cambiar_password_usuario_id(self, user_id, nueva_password):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE usuarios SET password = ? WHERE id = ?", (hash_password(nueva_password), user_id))
            conn.commit()

    def obtener_usuario_por_correo(self, correo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, correo, rol, nombre, ISNULL(telefono, '') AS telefono,
                       ISNULL(foto, '') AS foto, CAST(ISNULL(activo, 1) AS INT) AS activo
                FROM usuarios WHERE LOWER(correo) = LOWER(?)
                """,
                (correo,),
            )
            return self._fila_a_dict(cur)

    def obtener_usuario_por_id(self, user_id):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT id, correo, rol, nombre, ISNULL(telefono, '') AS telefono,
                       ISNULL(foto, '') AS foto, CAST(ISNULL(activo, 1) AS INT) AS activo
                FROM usuarios WHERE id = ?
                """,
                (user_id,),
            )
            return self._fila_a_dict(cur)

    def actualizar_password_por_correo(self, correo, nueva_password):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                "UPDATE usuarios SET password = ? WHERE LOWER(correo) = LOWER(?)",
                (hash_password(nueva_password), correo),
            )
            conn.commit()

    def actualizar_perfil_usuario(self, user_id, nombre, correo, telefono, foto, nueva_password=None):
        with self.conectar() as conn:
            cur = conn.cursor()
            if nueva_password:
                cur.execute(
                    """
                    UPDATE usuarios
                    SET nombre = ?, correo = ?, telefono = ?, foto = ?, password = ?
                    WHERE id = ?
                    """,
                    (nombre, correo, telefono, foto, hash_password(nueva_password), user_id),
                )
            else:
                cur.execute(
                    """
                    UPDATE usuarios
                    SET nombre = ?, correo = ?, telefono = ?, foto = ?
                    WHERE id = ?
                    """,
                    (nombre, correo, telefono, foto, user_id),
                )
            conn.commit()

    def copiar_foto_perfil(self, ruta_origen, user_id):
        if not ruta_origen or not os.path.exists(ruta_origen):
            return ""
        ext = os.path.splitext(ruta_origen)[1].lower()
        if ext not in [".png", ".jpg", ".jpeg", ".webp", ".bmp"]:
            ext = ".png"
        nombre_archivo = f"perfil_{user_id}_{int(datetime.now().timestamp())}{ext}"
        destino = os.path.join(self.perfiles_dir, nombre_archivo)
        shutil.copy2(ruta_origen, destino)
        return os.path.join("imagenes_perfiles", nombre_archivo)

    # --- PRODUCTOS Y MERMAS ---
    def obtener_productos(self, categoria="Todos", busqueda=""):
        query = (
            "SELECT codigo, nombre, categoria, CAST(ISNULL(costo, 0) AS FLOAT) AS costo, "
            "CAST(precio AS FLOAT) AS precio, stock, ISNULL(imagen, '') AS imagen "
            "FROM productos WHERE 1=1"
        )
        params = []
        if categoria and categoria != "Todos":
            query += " AND categoria = ?"
            params.append(categoria)
        if busqueda:
            query += " AND (LOWER(nombre) LIKE ? OR LOWER(codigo) LIKE ?)"
            patron = f"%{busqueda.lower()}%"
            params.extend([patron, patron])
        query += " ORDER BY categoria, codigo"
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(query, params)
            return self._filas_a_dicts(cur)

    def obtener_producto_por_codigo(self, codigo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                SELECT codigo, nombre, categoria, CAST(ISNULL(costo, 0) AS FLOAT) AS costo,
                       CAST(precio AS FLOAT) AS precio, stock, ISNULL(imagen, '') AS imagen
                FROM productos WHERE LOWER(codigo) = LOWER(?)
                """,
                (codigo,),
            )
            return self._fila_a_dict(cur)

    def insertar_producto(self, codigo, nombre, categoria, costo, precio, stock, imagen):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                "INSERT INTO productos (codigo, nombre, categoria, costo, precio, stock, imagen) VALUES (?, ?, ?, ?, ?, ?, ?)",
                (codigo, nombre, categoria, costo, precio, stock, imagen),
            )
            conn.commit()

    def actualizar_producto(self, codigo_original, codigo_nuevo, nombre, categoria, costo, precio, stock, imagen):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE productos
                SET codigo = ?, nombre = ?, categoria = ?, costo = ?, precio = ?, stock = ?, imagen = ?
                WHERE codigo = ?
                """,
                (codigo_nuevo, nombre, categoria, costo, precio, stock, imagen, codigo_original),
            )
            conn.commit()

    def sumar_stock(self, codigo, cantidad):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("UPDATE productos SET stock = stock + ? WHERE codigo = ?", (cantidad, codigo))
            conn.commit()

    def registrar_merma(self, codigo, cantidad, motivo, usuario):
        prod = self.obtener_producto_por_codigo(codigo)
        if not prod:
            raise ValueError("Producto no encontrado.")
        if cantidad > prod["stock"]:
            raise ValueError(f"Stock insuficiente ({prod['stock']} disponibles).")
        costo_perdido = float(prod["costo"]) * cantidad
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO mermas (fecha, codigo_producto, nombre_producto, cantidad, costo_perdido, motivo, usuario)
                VALUES (GETDATE(), ?, ?, ?, ?, ?, ?)
                """,
                (codigo, prod["nombre"], cantidad, costo_perdido, motivo, usuario),
            )
            cur.execute("UPDATE productos SET stock = stock - ? WHERE codigo = ?", (cantidad, codigo))
            conn.commit()

    def eliminar_producto(self, codigo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("DELETE FROM productos WHERE codigo = ?", (codigo,))
            conn.commit()

    # --- CONSULTAS AVANZADAS PARA REPORTES COMPLETOS ---
    def obtener_ventas_rango(self, filtro_periodo="HOY_Y_AYER", fecha_inicio=None, fecha_fin=None):
        query = """
            SELECT v.id, v.fecha, v.vendedor,
                   ISNULL(v.cliente_nombre, 'Cliente General (Mostrador)') AS cliente_nombre,
                   v.items,
                   CAST(v.total AS FLOAT) AS total,
                   CAST(ISNULL(v.costo_total, 0) AS FLOAT) AS costo_total,
                   CAST(ISNULL(v.ganancia, 0) AS FLOAT) AS ganancia,
                   ISNULL(v.metodo_pago, 'EFECTIVO') AS metodo_pago,
                   ISNULL(v.referencia_pago, '') AS referencia_pago,
                   ISNULL(v.estado, 'COMPLETADA') AS estado,
                   ISNULL(v.motivo_anulacion, '') AS motivo_anulacion
            FROM ventas v
            WHERE 1=1
        """
        params = []
        if filtro_periodo == "HOY":
            query += " AND CAST(v.fecha AS DATE) = CAST(GETDATE() AS DATE)"
        elif filtro_periodo == "AYER":
            query += " AND CAST(v.fecha AS DATE) = CAST(DATEADD(DAY, -1, GETDATE()) AS DATE)"
        elif filtro_periodo == "HOY_Y_AYER":
            query += " AND CAST(v.fecha AS DATE) >= CAST(DATEADD(DAY, -1, GETDATE()) AS DATE)"
        elif filtro_periodo == "7_DIAS":
            query += " AND CAST(v.fecha AS DATE) >= CAST(DATEADD(DAY, -6, GETDATE()) AS DATE)"
        elif filtro_periodo == "ESTE_MES":
            query += " AND YEAR(v.fecha) = YEAR(GETDATE()) AND MONTH(v.fecha) = MONTH(GETDATE())"
        elif filtro_periodo == "PERSONALIZADO" and fecha_inicio and fecha_fin:
            query += " AND CAST(v.fecha AS DATE) BETWEEN ? AND ?"
            params.extend([fecha_inicio, fecha_fin])

        query += " ORDER BY v.fecha DESC, v.id DESC"
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(query, params)
            return self._filas_a_dicts(cur)

    def obtener_ventas(self, filtro_periodo="TODAS"):
        return self.obtener_ventas_rango(filtro_periodo=filtro_periodo)

    def obtener_detalle_ventas_rango(self, filtro_periodo="HOY_Y_AYER", fecha_inicio=None, fecha_fin=None):
        query = """
            SELECT v.id AS venta_id, v.fecha, v.vendedor,
                   ISNULL(v.cliente_nombre, 'Cliente General (Mostrador)') AS cliente_nombre,
                   ISNULL(v.metodo_pago, 'EFECTIVO') AS metodo_pago,
                   ISNULL(v.estado, 'COMPLETADA') AS estado,
                   dv.codigo_producto, dv.nombre_producto, dv.categoria, dv.cantidad,
                   CAST(ISNULL(dv.costo_unitario, 0) AS FLOAT) AS costo_unitario,
                   CAST(dv.precio_unitario AS FLOAT) AS precio_unitario,
                   CAST(dv.subtotal AS FLOAT) AS subtotal,
                   CAST(ISNULL(dv.ganancia_item, 0) AS FLOAT) AS ganancia_item
            FROM detalle_ventas dv
            JOIN ventas v ON v.id = dv.venta_id
            WHERE 1=1
        """
        params = []
        if filtro_periodo == "HOY":
            query += " AND CAST(v.fecha AS DATE) = CAST(GETDATE() AS DATE)"
        elif filtro_periodo == "AYER":
            query += " AND CAST(v.fecha AS DATE) = CAST(DATEADD(DAY, -1, GETDATE()) AS DATE)"
        elif filtro_periodo == "HOY_Y_AYER":
            query += " AND CAST(v.fecha AS DATE) >= CAST(DATEADD(DAY, -1, GETDATE()) AS DATE)"
        elif filtro_periodo == "7_DIAS":
            query += " AND CAST(v.fecha AS DATE) >= CAST(DATEADD(DAY, -6, GETDATE()) AS DATE)"
        elif filtro_periodo == "ESTE_MES":
            query += " AND YEAR(v.fecha) = YEAR(GETDATE()) AND MONTH(v.fecha) = MONTH(GETDATE())"
        elif filtro_periodo == "PERSONALIZADO" and fecha_inicio and fecha_fin:
            query += " AND CAST(v.fecha AS DATE) BETWEEN ? AND ?"
            params.extend([fecha_inicio, fecha_fin])

        query += " ORDER BY v.fecha DESC, v.id DESC, dv.id ASC"
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(query, params)
            return self._filas_a_dicts(cur)

    def obtener_mermas_recientes(self, limite=30):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                f"""
                SELECT TOP ({int(limite)}) id, fecha, codigo_producto, nombre_producto,
                       cantidad, CAST(costo_perdido AS FLOAT) AS costo_perdido, motivo, usuario
                FROM mermas
                ORDER BY fecha DESC
                """
            )
            return self._filas_a_dicts(cur)

    def anular_venta_y_restaurar_stock(self, venta_id, motivo):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute("SELECT ISNULL(estado, 'COMPLETADA') FROM ventas WHERE id = ?", (venta_id,))
            fila = cur.fetchone()
            if not fila:
                raise ValueError("La venta no existe.")
            if fila[0] == "ANULADA":
                raise ValueError("Esta venta ya fue anulada anteriormente.")

            cur.execute("SELECT codigo_producto, cantidad FROM detalle_ventas WHERE venta_id = ?", (venta_id,))
            detalles = cur.fetchall()
            for cod_p, cant_p in detalles:
                cur.execute("UPDATE productos SET stock = stock + ? WHERE codigo = ?", (cant_p, cod_p))

            cur.execute(
                "UPDATE ventas SET estado = 'ANULADA', motivo_anulacion = ? WHERE id = ?",
                (motivo, venta_id),
            )
            conn.commit()

    def obtener_estadisticas_ventas(self):
        with self.conectar() as conn:
            cur = conn.cursor()
            cur.execute(
                "SELECT CAST(total AS FLOAT) FROM ventas WHERE ISNULL(estado, 'COMPLETADA') = 'COMPLETADA' ORDER BY id ASC"
            )
            montos = [float(r[0]) for r in cur.fetchall()]

            cur.execute("""
                SELECT TOP 8 dv.nombre_producto, SUM(dv.cantidad) AS unidades
                FROM detalle_ventas dv
                JOIN ventas v ON v.id = dv.venta_id
                WHERE ISNULL(v.estado, 'COMPLETADA') = 'COMPLETADA'
                GROUP BY dv.codigo_producto, dv.nombre_producto
                ORDER BY unidades DESC
            """)
            top_productos = [(r[0], int(r[1])) for r in cur.fetchall()]

            cur.execute("""
                SELECT dv.categoria, SUM(dv.cantidad) AS unidades, CAST(SUM(dv.subtotal) AS FLOAT) AS ingresos
                FROM detalle_ventas dv
                JOIN ventas v ON v.id = dv.venta_id
                WHERE ISNULL(v.estado, 'COMPLETADA') = 'COMPLETADA'
                GROUP BY dv.categoria
                ORDER BY unidades DESC
            """)
            por_categoria = [
                {"categoria": r[0], "unidades": int(r[1]), "ingresos": float(r[2])}
                for r in cur.fetchall()
            ]

            cur.execute("""
                SELECT ISNULL(metodo_pago, 'EFECTIVO') AS metodo, COUNT(*) AS conteo, CAST(SUM(total) AS FLOAT) AS monto
                FROM ventas
                WHERE ISNULL(estado, 'COMPLETADA') = 'COMPLETADA'
                GROUP BY ISNULL(metodo_pago, 'EFECTIVO')
            """)
            por_metodo = [
                {"metodo": r[0], "conteo": int(r[1]), "monto": float(r[2])}
                for r in cur.fetchall()
            ]
        return montos, top_productos, por_categoria, por_metodo

    def copiar_imagen_a_proyecto(self, ruta_origen, codigo_producto):
        if not ruta_origen or not os.path.exists(ruta_origen):
            return ""
        ext = os.path.splitext(ruta_origen)[1].lower()
        if ext not in [".png", ".jpg", ".jpeg", ".webp", ".bmp"]:
            ext = ".png"
        nombre_archivo = f"{codigo_producto.lower()}_{int(datetime.now().timestamp())}{ext}"
        destino = os.path.join(self.img_dir, nombre_archivo)
        shutil.copy2(ruta_origen, destino)
        return os.path.join("imagenes_productos", nombre_archivo)

    def crear_respaldo_zip(self, ruta_destino_zip):
        with zipfile.ZipFile(ruta_destino_zip, "w", zipfile.ZIP_DEFLATED) as zf:
            for carpeta, nombre_arc in [
                (self.img_dir, "imagenes_productos"),
                (self.perfiles_dir, "imagenes_perfiles"),
                (self.qr_dir, "imagenes_qr"),
            ]:
                if os.path.exists(carpeta):
                    for raiz, _dirs, archivos in os.walk(carpeta):
                        for arch in archivos:
                            ruta_abs = os.path.join(raiz, arch)
                            rel = os.path.relpath(ruta_abs, carpeta)
                            zf.write(ruta_abs, arcname=os.path.join(nombre_arc, rel))

    def restaurar_respaldo_zip(self, ruta_zip):
        if not os.path.exists(ruta_zip):
            raise FileNotFoundError("El archivo ZIP no existe.")
        with zipfile.ZipFile(ruta_zip, "r") as zf:
            zf.extractall(BASE_DIR)
