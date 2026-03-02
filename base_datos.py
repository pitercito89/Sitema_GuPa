import os
import re
import sqlite3
import sys

import openpyxl


def connect_db(path=None):
    conn = sqlite3.connect(path or get_db_path())
    try:
        conn.execute("PRAGMA foreign_keys = ON")
    except Exception:
        pass
    try:
        conn.execute("PRAGMA busy_timeout = 5000")
    except Exception:
        pass
    return conn


def get_db_path():
    if getattr(sys, "frozen", False):
        base = os.path.join(os.path.expanduser("~"), "AppData", "Local", "Sistema_Paola")
        try:
            os.makedirs(base, exist_ok=True)
        except Exception:
            base = os.path.dirname(sys.executable)
    else:
        base = os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "sistema_ventas.db")


def get_log_path():
    base = os.path.dirname(get_db_path())
    return os.path.join(base, "logs.txt")


def log_error(msg, exc=None):
    try:
        from datetime import datetime

        ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        path = get_log_path()
        with open(path, "a", encoding="utf-8") as f:
            if exc is not None:
                f.write(f"[{ts}] {msg}: {exc}\n")
            else:
                f.write(f"[{ts}] {msg}\n")
    except Exception:
        pass


def _to_float_non_negative(value, default=0.0):
    try:
        n = float(value)
        return n if n >= 0 else default
    except Exception:
        return default


def _to_int_non_negative(value, default=0):
    try:
        n = int(float(value))
        return n if n >= 0 else default
    except Exception:
        return default


def _normalize_text(value):
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in {"nan", "none"} else text


def asegurar_tabla_detalle_venta():
    try:
        conn = connect_db(get_db_path())
        cursor = conn.cursor()
        cursor.execute(
            """
        CREATE TABLE IF NOT EXISTS detalle_venta (
            id_detalle INTEGER PRIMARY KEY AUTOINCREMENT,
            id_venta INTEGER NOT NULL,
            id_producto INTEGER NOT NULL,
            cantidad REAL NOT NULL CHECK (cantidad > 0),
            precio_unitario REAL NOT NULL CHECK (precio_unitario >= 0),
            costo_unitario_venta REAL DEFAULT 0 CHECK (costo_unitario_venta >= 0),
            FOREIGN KEY (id_venta) REFERENCES ventas(id_venta),
            FOREIGN KEY (id_producto) REFERENCES productos(id_producto)
        )
        """
        )
        cursor.execute("PRAGMA table_info('detalle_venta')")
        cols = {r[1] for r in cursor.fetchall()}
        if "costo_unitario_venta" not in cols:
            cursor.execute("ALTER TABLE detalle_venta ADD COLUMN costo_unitario_venta REAL DEFAULT 0")
            cursor.execute(
                """
                UPDATE detalle_venta
                SET costo_unitario_venta = COALESCE(
                    (SELECT p.costo_unitario FROM productos p WHERE p.id_producto = detalle_venta.id_producto),
                    (SELECT p.precio_compra FROM productos p WHERE p.id_producto = detalle_venta.id_producto),
                    0
                )
                WHERE costo_unitario_venta IS NULL OR costo_unitario_venta = 0
                """
            )
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_detalle_venta_id_venta ON detalle_venta(id_venta)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_detalle_venta_id_producto ON detalle_venta(id_producto)")
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        log_error("No se pudo asegurar tabla detalle_venta", e)
        return False


def crear_base_datos():
    ruta_db = get_db_path()
    print(f"Intentando conectar a la base de datos en: {ruta_db}")
    first_time = not os.path.exists(ruta_db)

    try:
        conn = connect_db(ruta_db)
        cursor = conn.cursor()

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS productos (
                id_producto INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE NOT NULL,
                nombre TEXT NOT NULL,
                unidad_medida TEXT,
                descripcion TEXT,
                precio_compra REAL NOT NULL DEFAULT 0.0 CHECK (precio_compra >= 0),
                costo_unitario REAL DEFAULT 0.0 CHECK (costo_unitario >= 0),
                precio_venta REAL NOT NULL DEFAULT 0.0 CHECK (precio_venta >= 0),
                precio_venta_unitario REAL DEFAULT 0.0 CHECK (precio_venta_unitario >= 0),
                stock INTEGER NOT NULL DEFAULT 0 CHECK (stock >= 0),
                activo INTEGER NOT NULL DEFAULT 1,
                fecha_agregado TIMESTAMP DEFAULT CURRENT_TIMESTAMP
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS clientes (
                id_cliente INTEGER PRIMARY KEY AUTOINCREMENT,
                nit_ci_cex TEXT UNIQUE,
                nombre_razon_social TEXT NOT NULL,
                codigo_cliente TEXT,
                telefono TEXT,
                email TEXT,
                direccion TEXT,
                fecha_registro DATE DEFAULT (date('now'))
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS ventas (
                id_venta INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha DATETIME NOT NULL,
                id_cliente INTEGER,
                total_venta REAL DEFAULT 0.0,
                costo_total REAL DEFAULT 0.0,
                ganancia REAL DEFAULT 0.0,
                estado TEXT DEFAULT 'COMPLETADA',
                FOREIGN KEY (id_cliente) REFERENCES clientes(id_cliente)
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS compras (
                id_compra INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha DATETIME NOT NULL,
                proveedor TEXT,
                total_compra REAL,
                observaciones TEXT
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS detalle_compras (
                id_detalle_compra INTEGER PRIMARY KEY AUTOINCREMENT,
                id_compra INTEGER,
                id_producto INTEGER,
                tipo_empaque TEXT,
                cajas INTEGER DEFAULT 0,
                unidades_por_caja INTEGER DEFAULT 0,
                unidades_sueltas INTEGER DEFAULT 0,
                total_unidades INTEGER DEFAULT 0,
                precio_unitario REAL DEFAULT 0,
                precio_caja REAL DEFAULT 0,
                cantidad REAL,
                costo_unitario REAL,
                subtotal REAL,
                cantidad_unidades INTEGER,
                FOREIGN KEY (id_compra) REFERENCES compras(id_compra),
                FOREIGN KEY (id_producto) REFERENCES productos(id_producto)
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS gastos (
                id_gasto INTEGER PRIMARY KEY AUTOINCREMENT,
                fecha DATE NOT NULL,
                concepto TEXT,
                monto REAL CHECK (monto >= 0),
                categoria TEXT
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS activos_fijos (
                id_activo INTEGER PRIMARY KEY AUTOINCREMENT,
                codigo TEXT UNIQUE NOT NULL,
                nombre TEXT NOT NULL,
                categoria TEXT,
                descripcion TEXT,
                cantidad INTEGER NOT NULL DEFAULT 1 CHECK (cantidad >= 1),
                costo_unitario REAL NOT NULL DEFAULT 0.0 CHECK (costo_unitario >= 0),
                costo_total REAL NOT NULL DEFAULT 0.0 CHECK (costo_total >= 0),
                fecha_compra DATE,
                estado TEXT DEFAULT 'ACTIVO',
                ubicacion TEXT,
                observaciones TEXT,
                fecha_registro DATE DEFAULT (date('now'))
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS venta_edits (
                id_edit INTEGER PRIMARY KEY AUTOINCREMENT,
                id_venta INTEGER,
                usuario TEXT,
                fecha DATETIME DEFAULT CURRENT_TIMESTAMP,
                accion TEXT,
                FOREIGN KEY (id_venta) REFERENCES ventas(id_venta)
            )
            """
        )

        cursor.execute(
            """
            CREATE TABLE IF NOT EXISTS detalle_venta (
                id_detalle INTEGER PRIMARY KEY AUTOINCREMENT,
                id_venta INTEGER NOT NULL,
                id_producto INTEGER NOT NULL,
                cantidad REAL NOT NULL CHECK (cantidad > 0),
                precio_unitario REAL NOT NULL CHECK (precio_unitario >= 0),
                costo_unitario_venta REAL DEFAULT 0 CHECK (costo_unitario_venta >= 0),
                FOREIGN KEY (id_venta) REFERENCES ventas(id_venta),
                FOREIGN KEY (id_producto) REFERENCES productos(id_producto)
            )
            """
        )

        cursor.execute("PRAGMA table_info('productos')")
        cols = [r[1] for r in cursor.fetchall()]

        def add_column_if_missing(col_def, col_name):
            if col_name not in cols:
                cursor.execute(f"ALTER TABLE productos ADD COLUMN {col_def}")

        add_column_if_missing("unidad_medida TEXT", "unidad_medida")
        add_column_if_missing("costo_unitario REAL DEFAULT 0.0", "costo_unitario")
        add_column_if_missing("precio_venta_unitario REAL DEFAULT 0.0", "precio_venta_unitario")
        add_column_if_missing("activo INTEGER NOT NULL DEFAULT 1", "activo")

        try:
            cursor.execute("PRAGMA table_info('ventas')")
            vcols = [r[1] for r in cursor.fetchall()]
            if "estado" not in vcols:
                cursor.execute("ALTER TABLE ventas ADD COLUMN estado TEXT DEFAULT 'COMPLETADA'")
        except Exception:
            pass

        try:
            cursor.execute("PRAGMA table_info('detalle_venta')")
            dvcols = [r[1] for r in cursor.fetchall()]
            if "costo_unitario_venta" not in dvcols:
                cursor.execute("ALTER TABLE detalle_venta ADD COLUMN costo_unitario_venta REAL DEFAULT 0")
        except Exception:
            pass

        cursor.execute("CREATE INDEX IF NOT EXISTS idx_ventas_fecha ON ventas(fecha)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_gastos_fecha ON gastos(fecha)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_activos_fijos_fecha_compra ON activos_fijos(fecha_compra)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_activos_fijos_categoria ON activos_fijos(categoria)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_detalle_venta_id_venta ON detalle_venta(id_venta)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_detalle_venta_id_producto ON detalle_venta(id_producto)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_detalle_compras_id_compra ON detalle_compras(id_compra)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_detalle_compras_id_producto ON detalle_compras(id_producto)")
        cursor.execute("CREATE INDEX IF NOT EXISTS idx_venta_edits_id_venta ON venta_edits(id_venta)")

        cursor.execute(
            """
            CREATE TRIGGER IF NOT EXISTS trg_productos_stock_non_negative_insert
            BEFORE INSERT ON productos
            FOR EACH ROW
            WHEN NEW.stock < 0
            BEGIN
                SELECT RAISE(ABORT, 'Stock no puede ser negativo');
            END;
            """
        )
        cursor.execute(
            """
            CREATE TRIGGER IF NOT EXISTS trg_productos_stock_non_negative_update
            BEFORE UPDATE OF stock ON productos
            FOR EACH ROW
            WHEN NEW.stock < 0
            BEGIN
                SELECT RAISE(ABORT, 'Stock no puede ser negativo');
            END;
            """
        )

        conn.commit()
        conn.close()

        if first_time:
            print("Base de datos y tablas creadas exitosamente!")
        else:
            print("Base de datos actualizada (tablas/columnas creadas si faltaban).")
    except sqlite3.Error as e:
        log_error("Error al conectar o crear la base de datos", e)
        print(f"Error al conectar o crear la base de datos: {e}")


def importar_desde_excel(ruta_excel, update_existing=True, add_stock=True):
    """
    Importa productos desde Excel a la tabla productos.
    Espera columnas (insensible a mayusculas): codigo, nombre, descripcion,
    precio_compra, precio_venta, stock.
    """
    try:
        import pandas as pd
    except Exception as e:
        raise RuntimeError("Pandas no esta instalado. Instala: pip install pandas openpyxl") from e

    if not os.path.exists(ruta_excel):
        raise FileNotFoundError(f"No existe el archivo: {ruta_excel}")

    df = pd.read_excel(ruta_excel)
    if df.empty:
        raise ValueError("El archivo Excel esta vacio")

    cols_map = {c.lower().strip(): c for c in df.columns}

    def find_col(names_list, default=None):
        for name in names_list:
            if name in cols_map:
                return df[cols_map[name]]
        return pd.Series([default] * len(df))

    codigo_s = find_col(["codigo", "cod", "codigo_producto", "product_code"], "")
    nombre_s = find_col(["nombre", "product", "producto", "name"], "")
    descripcion_s = find_col(["descripcion", "desc", "description"], "")
    precio_compra_s = find_col(["precio_compra", "cost", "costo", "purchase_price"], 0.0)
    precio_venta_s = find_col(["precio_venta", "price", "venta", "sale_price"], 0.0)
    stock_s = find_col(["stock", "cantidad", "qty", "quantity"], 0)

    inserted = 0
    updated = 0
    skipped = 0
    errors = []

    db_path = get_db_path()
    conn = connect_db(db_path)
    cursor = conn.cursor()

    for idx in range(len(df)):
        try:
            codigo = _normalize_text(codigo_s.iloc[idx]) if pd.notna(codigo_s.iloc[idx]) else ""
            nombre = _normalize_text(nombre_s.iloc[idx]) if pd.notna(nombre_s.iloc[idx]) else ""
            descripcion = _normalize_text(descripcion_s.iloc[idx]) if pd.notna(descripcion_s.iloc[idx]) else ""
            precio_compra = _to_float_non_negative(precio_compra_s.iloc[idx], 0.0) if pd.notna(precio_compra_s.iloc[idx]) else 0.0
            precio_venta = _to_float_non_negative(precio_venta_s.iloc[idx], 0.0) if pd.notna(precio_venta_s.iloc[idx]) else 0.0
            stock = _to_int_non_negative(stock_s.iloc[idx], 0) if pd.notna(stock_s.iloc[idx]) else 0

            if not codigo or not nombre:
                skipped += 1
                continue

            cursor.execute("SELECT id_producto, stock FROM productos WHERE codigo = ?", (codigo,))
            row = cursor.fetchone()

            if row:
                id_producto, stock_existente = row
                if update_existing:
                    nuevo_stock = (stock_existente + stock) if add_stock else stock
                    nuevo_stock = max(0, int(nuevo_stock))
                    cursor.execute(
                        """
                        UPDATE productos
                        SET nombre = ?, descripcion = ?, precio_compra = ?, precio_venta = ?, stock = ?
                        WHERE id_producto = ?
                        """,
                        (nombre, descripcion, precio_compra, precio_venta, nuevo_stock, id_producto),
                    )
                    updated += 1
                else:
                    skipped += 1
            else:
                cursor.execute(
                    """
                    INSERT INTO productos (codigo, nombre, descripcion, precio_compra, precio_venta, stock)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (codigo, nombre, descripcion, precio_compra, precio_venta, stock),
                )
                inserted += 1

        except sqlite3.IntegrityError as e:
            errors.append(f"Fila {idx + 1} - Duplicado o error integridad: {e}")
        except Exception as e:
            errors.append(f"Fila {idx + 1}: {str(e)}")

    conn.commit()
    conn.close()

    return {
        "inserted": inserted,
        "updated": updated,
        "skipped": skipped,
        "errors": errors,
        "total_filas": len(df),
        "db_path": db_path,
        "source": os.path.abspath(ruta_excel),
    }


def importar_desde_excel_generar_codigos(ruta_excel, nombre_cols=None, precio_cols=None, prefix="PRD"):
    """
    Importa productos desde Excel y genera codigos automaticos.
    Crea productos con stock = 0.
    """
    try:
        import pandas as pd
    except Exception as e:
        raise RuntimeError("Pandas no esta instalado. Instala: pip install pandas openpyxl") from e

    if nombre_cols is None:
        nombre_cols = ["producto", "product", "nombre", "name"]
    if precio_cols is None:
        precio_cols = ["precio venta unitario (bs)", "precio_venta", "precio venta", "price", "precio"]

    if not os.path.exists(ruta_excel):
        raise FileNotFoundError(f"No existe el archivo: {ruta_excel}")

    df = pd.read_excel(ruta_excel)
    if df.empty:
        raise ValueError("El archivo Excel esta vacio")

    cols_map = {c.lower().strip(): c for c in df.columns}

    def find_col_series(candidates, default=None):
        for c in candidates:
            if c in cols_map:
                return df[cols_map[c]]
        return pd.Series([default] * len(df))

    nombre_s = find_col_series([c.lower() for c in nombre_cols], "")
    precio_s = find_col_series([c.lower() for c in precio_cols], 0.0)

    inserted = 0
    errors = []

    db_path = get_db_path()
    conn = connect_db(db_path)
    cursor = conn.cursor()

    cursor.execute("SELECT codigo FROM productos WHERE codigo LIKE ?", (f"{prefix}%",))
    existing_codes = [r[0] for r in cursor.fetchall()]
    max_idx = 0
    for code in existing_codes:
        m = re.search(r"(\d+)$", code or "")
        if m:
            try:
                val = int(m.group(1))
                if val > max_idx:
                    max_idx = val
            except Exception:
                pass

    next_idx = max_idx + 1

    for idx in range(len(df)):
        try:
            nombre = _normalize_text(nombre_s.iloc[idx]) if pd.notna(nombre_s.iloc[idx]) else ""
            precio_venta = _to_float_non_negative(precio_s.iloc[idx], 0.0) if pd.notna(precio_s.iloc[idx]) else 0.0

            if not nombre:
                errors.append(f"Fila {idx + 1}: nombre vacio")
                continue

            codigo = f"{prefix}{next_idx:04d}"
            next_idx += 1

            cursor.execute(
                """
                INSERT INTO productos (codigo, nombre, descripcion, precio_compra, precio_venta, stock)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (codigo, nombre, "", 0.0, precio_venta, 0),
            )
            inserted += 1

        except sqlite3.IntegrityError as e:
            errors.append(f"Fila {idx + 1} - Integridad: {e}")
        except Exception as e:
            errors.append(f"Fila {idx + 1}: {e}")

    conn.commit()
    conn.close()

    return {
        "inserted": inserted,
        "errors": errors,
        "total_filas": len(df),
        "db_path": db_path,
        "source": os.path.abspath(ruta_excel),
    }


if __name__ == "__main__":
    crear_base_datos()
