import sqlite3

from base_datos import get_db_path



try:

    conn = sqlite3.connect(get_db_path())

    cur = conn.cursor()

    # Verificar si venta_edits existe

    cur.execute("SELECT name FROM sqlite_master WHERE type='table' AND name='venta_edits'")

    exists = cur.fetchone()

    if exists:

        print("✓ Tabla venta_edits existe")

        # Ver estructura

        cur.execute("PRAGMA table_info(venta_edits)")

        cols = cur.fetchall()

        print("Columnas:")

        for col in cols:

            print(f"  {col[1]} ({col[2]})")

        # Ver datos

        cur.execute("SELECT COUNT(*) FROM venta_edits")

        count = cur.fetchone()[0]

        print(f"Registros: {count}")

    else:

        print("✗ Tabla venta_edits NO existe")

    conn.close()

except Exception as e:

    print(f"Error: {e}")

