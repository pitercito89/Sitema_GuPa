import sys

import sqlite3



from PySide6.QtWidgets import (

    QApplication, QMainWindow, QWidget, QVBoxLayout,

    QLabel, QDialog, QFormLayout, QLineEdit,

    QPushButton, QSpinBox, QDoubleSpinBox, QTableWidget, QTableWidgetItem,

    QMessageBox, QHBoxLayout, QFileDialog, QInputDialog, QComboBox, QDateEdit, QStyledItemDelegate

)

from PySide6.QtWidgets import QFrame

from PySide6.QtCore import Qt, QDate

from PySide6.QtGui import QAction, QPixmap, QIcon



from base_datos import crear_base_datos, importar_desde_excel, get_db_path, importar_desde_excel_generar_codigos, asegurar_tabla_detalle_venta

import json

import os
from datetime import datetime, timedelta



# Configuración simple en JSON para guardar usuario por defecto

CONFIG_FILE = os.path.join(os.path.dirname(__file__), 'config.json')



def load_config():

    try:

        with open(CONFIG_FILE, 'r', encoding='utf-8') as f:

            return json.load(f)

    except Exception:

        return {}



def save_config(cfg: dict) -> bool:

    try:

        os.makedirs(os.path.dirname(CONFIG_FILE), exist_ok=True)

        with open(CONFIG_FILE, 'w', encoding='utf-8') as f:

            json.dump(cfg, f, ensure_ascii=False, indent=2)

        return True

    except Exception:

        return False



def get_default_usuario() -> str:

    return str(load_config().get('default_usuario') or '').strip()



def set_default_usuario(u: str):

    cfg = load_config()

    cfg['default_usuario'] = u.strip()

    save_config(cfg)



# ===============================

# HELPERS

# ===============================

def fetch_scalar(cur, query, params=None, default=0.0):

    try:

        cur.execute(query, params or ())

        row = cur.fetchone()

        if not row:

            return default

        val = row[0]

        return default if val is None else val

    except Exception:

        return default



def set_money_label(label, value):

    try:

        label.setText(f"{float(value):.2f}")

    except Exception:

        label.setText(str(value))


def get_product_cost(cur, id_producto):
    try:
        cur.execute("SELECT costo_unitario, precio_compra FROM productos WHERE id_producto = ?", (id_producto,))
        row = cur.fetchone()
    except Exception:
        row = None
    if not row:
        return 0.0
    costo_unit = row[0]
    precio_compra = row[1]
    try:
        costo_unit = float(costo_unit or 0.0)
    except Exception:
        costo_unit = 0.0
    if costo_unit > 0:
        return costo_unit
    try:
        return float(precio_compra or 0.0)
    except Exception:
        return 0.0


def compute_weighted_cost(old_stock, old_cost, added_units, added_cost):
    try:
        old_stock = float(old_stock or 0.0)
        old_cost = float(old_cost or 0.0)
        added_units = float(added_units or 0.0)
        added_cost = float(added_cost or 0.0)
    except Exception:
        return float(added_cost or 0.0)
    if added_units <= 0:
        return old_cost
    total_units = old_stock + added_units
    if total_units <= 0:
        return added_cost
    return (old_stock * old_cost + added_units * added_cost) / total_units


class IntSpinBoxDelegate(QStyledItemDelegate):
    def __init__(self, min_value=1, max_value=9999999, parent=None):
        super().__init__(parent)
        self._min = int(min_value)
        self._max = int(max_value)

    def createEditor(self, parent, option, index):
        editor = QSpinBox(parent)
        editor.setRange(self._min, self._max)
        return editor

    def setEditorData(self, editor, index):
        try:
            val = int(float(index.data()))
        except Exception:
            val = self._min
        editor.setValue(val)

    def setModelData(self, editor, model, index):
        model.setData(index, int(editor.value()))


def generar_pdf_venta(info_venta, productos, out_path=None):

    try:
        from reportlab.lib.pagesizes import A4
        from reportlab.lib import colors
        from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
        from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    except Exception as e:
        return False, f"No se pudo importar reportlab: {e}"

    try:
        ts = info_venta.get("fecha_archivo") or datetime.now()
        if isinstance(ts, str):
            try:
                ts = datetime.fromisoformat(ts)
            except Exception:
                ts = datetime.now()
        if not out_path:
            filename = f"venta_{info_venta.get('id_venta','')}_{ts.strftime('%Y%m%d_%H%M%S')}.pdf"
            base_dir = os.path.dirname(os.path.abspath(__file__))
            out_dir = os.path.join(base_dir, "ventas_pdf")
            os.makedirs(out_dir, exist_ok=True)
            out_path = os.path.join(out_dir, filename)

        styles = getSampleStyleSheet()
        doc = SimpleDocTemplate(
            out_path,
            pagesize=A4,
            leftMargin=30,
            rightMargin=30,
            topMargin=28,
            bottomMargin=28,
        )

        brand_style = ParagraphStyle(
            "BrandStyle",
            parent=styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=20,
            leading=24,
            textColor=colors.white,
            alignment=1,
        )
        receipt_style = ParagraphStyle(
            "ReceiptStyle",
            parent=styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=10,
            leading=12,
            textColor=colors.HexColor("#DBEAFE"),
            alignment=1,
        )
        info_label = ParagraphStyle(
            "InfoLabel",
            parent=styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=9,
            textColor=colors.HexColor("#1F2937"),
        )
        info_value = ParagraphStyle(
            "InfoValue",
            parent=styles["Normal"],
            fontName="Helvetica",
            fontSize=9,
            textColor=colors.HexColor("#111827"),
        )
        foot_style = ParagraphStyle(
            "FootStyle",
            parent=styles["Normal"],
            fontName="Helvetica-Oblique",
            fontSize=8,
            alignment=1,
            textColor=colors.HexColor("#6B7280"),
        )

        elements = []

        header = Table(
            [
                [Paragraph("Tienda GuPa", brand_style)],
                [Paragraph("RECIBO DE VENTA", receipt_style)],
            ],
            colWidths=[doc.width],
        )
        header.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#1E3A8A")),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("LEFTPADDING", (0, 0), (-1, -1), 12),
            ("RIGHTPADDING", (0, 0), (-1, -1), 12),
            ("TOPPADDING", (0, 0), (-1, -1), 8),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ]))
        elements.append(header)
        elements.append(Spacer(1, 10))

        info = Table(
            [
                [Paragraph("Venta Nro:", info_label), Paragraph(str(info_venta.get("id_venta", "")), info_value)],
                [Paragraph("Fecha:", info_label), Paragraph(str(info_venta.get("fecha", "")), info_value)],
                [Paragraph("Cliente:", info_label), Paragraph(str(info_venta.get("cliente", "S/N")), info_value)],
            ],
            colWidths=[doc.width * 0.22, doc.width * 0.78],
        )
        info.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, -1), colors.HexColor("#F8FAFC")),
            ("BOX", (0, 0), (-1, -1), 0.6, colors.HexColor("#CBD5E1")),
            ("INNERGRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#E2E8F0")),
            ("LEFTPADDING", (0, 0), (-1, -1), 8),
            ("RIGHTPADDING", (0, 0), (-1, -1), 8),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        elements.append(info)
        elements.append(Spacer(1, 12))

        data = [["Codigo", "Producto", "Cantidad", "Precio Unit.", "Subtotal"]]
        total = 0.0
        for p in productos:
            codigo = p.get("codigo", "")
            nombre = p.get("nombre", "")
            cantidad = float(p.get("cantidad") or 0)
            precio = float(p.get("precio") or 0)
            subtotal = cantidad * precio
            total += subtotal
            cantidad_text = f"{int(cantidad)}" if float(cantidad).is_integer() else f"{cantidad:.2f}"
            data.append([str(codigo), str(nombre), cantidad_text, f"{precio:.2f}", f"{subtotal:.2f}"])

        table = Table(
            data,
            hAlign="LEFT",
            colWidths=[doc.width * 0.16, doc.width * 0.40, doc.width * 0.13, doc.width * 0.15, doc.width * 0.16],
        )
        table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#1F2937")),
            ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
            ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F8FAFC")]),
            ("GRID", (0, 0), (-1, -1), 0.45, colors.HexColor("#CBD5E1")),
            ("ALIGN", (2, 1), (-1, -1), "RIGHT"),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, -1), 9),
            ("LEFTPADDING", (0, 0), (-1, -1), 6),
            ("RIGHTPADDING", (0, 0), (-1, -1), 6),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        elements.append(table)
        elements.append(Spacer(1, 10))

        resumen = Table(
            [
                ["Subtotal Bs", f"{total:.2f}"],
                ["TOTAL Bs", f"{total:.2f}"],
            ],
            colWidths=[doc.width * 0.2, doc.width * 0.2],
            hAlign="RIGHT",
        )
        resumen.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#F1F5F9")),
            ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#DBEAFE")),
            ("TEXTCOLOR", (0, 1), (-1, 1), colors.HexColor("#1E3A8A")),
            ("BOX", (0, 0), (-1, -1), 0.7, colors.HexColor("#94A3B8")),
            ("INNERGRID", (0, 0), (-1, -1), 0.3, colors.HexColor("#CBD5E1")),
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica"),
            ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"),
            ("ALIGN", (1, 0), (1, -1), "RIGHT"),
            ("LEFTPADDING", (0, 0), (-1, -1), 7),
            ("RIGHTPADDING", (0, 0), (-1, -1), 7),
            ("TOPPADDING", (0, 0), (-1, -1), 5),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
        ]))
        elements.append(resumen)
        elements.append(Spacer(1, 14))
        elements.append(Paragraph("Gracias por su compra - Tienda GuPa", foot_style))

        doc.build(elements)
        return True, out_path
    except Exception as e:
        return False, f"No se pudo generar PDF: {e}"


def db_connect():

    conn = sqlite3.connect(get_db_path(), timeout=30)
    try:
        conn.execute('PRAGMA foreign_keys = ON')
    except Exception:
        pass
    try:
        conn.execute('PRAGMA busy_timeout = 5000')
    except Exception:
        pass
    return conn


def recompute_venta_totals(cur, id_venta):
    try:
        cur.execute("PRAGMA table_info('detalle_venta')")
        dvcols = {r[1] for r in cur.fetchall()}
    except Exception:
        dvcols = set()
    if "costo_unitario_venta" in dvcols:
        costo_expr = "COALESCE(NULLIF(dv.costo_unitario_venta, 0), p.costo_unitario, p.precio_compra, 0)"
    else:
        costo_expr = "COALESCE(p.costo_unitario, p.precio_compra, 0)"
    cur.execute(
        f"""
        SELECT
            COALESCE(SUM(dv.cantidad * dv.precio_unitario), 0),
            COALESCE(SUM(dv.cantidad * {costo_expr}), 0),
            COALESCE(SUM((dv.precio_unitario - {costo_expr}) * dv.cantidad), 0)
        FROM detalle_venta dv
        LEFT JOIN productos p ON p.id_producto = dv.id_producto
        WHERE dv.id_venta = ?
        """,
        (id_venta,),
    )
    total, costo_total, ganancia = cur.fetchone()

    cur.execute("PRAGMA table_info('ventas')")
    vcols = {r[1] for r in cur.fetchall()}

    if "total_venta" in vcols:
        if "costo_total" in vcols and "ganancia" in vcols:
            cur.execute(
                "UPDATE ventas SET total_venta = ?, costo_total = ?, ganancia = ? WHERE id_venta = ?",
                (total, costo_total, ganancia, id_venta),
            )
        else:
            cur.execute("UPDATE ventas SET total_venta = ? WHERE id_venta = ?", (total, id_venta))
    elif "total" in vcols:
        cur.execute("UPDATE ventas SET total = ? WHERE id_venta = ?", (total, id_venta))





# ===============================

# VENTANA AGREGAR PRODUCTO

# ===============================

class VentanaAgregarProducto(QDialog):

    def __init__(self, parent=None, on_saved=None):

        super().__init__(parent)
        self.on_saved = on_saved

        self.setWindowTitle("Agregar Producto")

        self.configurar_formulario()



    def configurar_formulario(self):

        layout = QFormLayout()



        self.codigo = QLineEdit()

        self.nombre = QLineEdit()

        self.descripcion = QLineEdit()



        self.precio_compra = QDoubleSpinBox()

        self.precio_compra.setRange(0.01, 999999.99)

        self.precio_compra.setDecimals(2)



        self.precio_venta = QDoubleSpinBox()

        self.precio_venta.setRange(0.01, 999999.99)

        self.precio_venta.setDecimals(2)



        self.stock = QSpinBox()

        self.stock.setRange(0, 9999)



        boton_guardar = QPushButton("Guardar Producto")

        boton_guardar.clicked.connect(self.guardar_producto)



        boton_cancelar = QPushButton("Cancelar")

        boton_cancelar.clicked.connect(self.close)



        layout.addRow("Código:", self.codigo)

        layout.addRow("Nombre:", self.nombre)

        layout.addRow("Descripción:", self.descripcion)

        layout.addRow("Precio Compra:", self.precio_compra)

        layout.addRow("Precio Venta:", self.precio_venta)

        layout.addRow("Stock Inicial:", self.stock)



        layout_botones = QHBoxLayout()

        layout_botones.addWidget(boton_guardar)

        layout_botones.addWidget(boton_cancelar)

        layout.addRow(layout_botones)



        self.setLayout(layout)



    def guardar_producto(self):

        codigo = self.codigo.text().strip()

        nombre = self.nombre.text().strip()

        descripcion = self.descripcion.text().strip()

        precio_compra = self.precio_compra.value()

        precio_venta = self.precio_venta.value()

        stock = self.stock.value()



        if not codigo or not nombre:

            QMessageBox.warning(

                self,

                "Datos incompletos",

                "El código y el nombre son obligatorios."

            )

            return



        try:
            with db_connect() as conn:
                cursor = conn.cursor()
                cursor.execute("""
                    INSERT INTO productos
                    (codigo, nombre, descripcion, precio_compra, precio_venta, stock)
                    VALUES (?, ?, ?, ?, ?, ?)
                """, (codigo, nombre, descripcion, precio_compra, precio_venta, stock))


            QMessageBox.information(

                self,

                "Éxito",

                "Producto guardado correctamente."

            )
            try:
                if callable(self.on_saved):
                    self.on_saved()
            except Exception:
                pass

            self.close()



        except sqlite3.IntegrityError:

            QMessageBox.critical(

                self,

                "Error",

                "El código del producto ya existe."

            )

        except Exception as e:

            QMessageBox.critical(

                self,

                "Error",

                f"No se pudo guardar el producto:\n{e}"

            )





# ===============================

# VENTANA VER PRODUCTOS

# ===============================

class VentanaVerProductos(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.setWindowTitle("Lista de Productos")

        self.setGeometry(150, 150, 900, 500)

        self.configurar_tabla()

        self.cargar_productos()



    def configurar_tabla(self):

        layout = QVBoxLayout()

        # Buscador por nombre
        busq_layout = QHBoxLayout()
        lbl_buscar = QLabel("Buscar:")
        self.txt_buscar = QLineEdit()
        self.txt_buscar.setPlaceholderText("Nombre o código del producto...")
        btn_limpiar = QPushButton("Limpiar")
        btn_limpiar.clicked.connect(lambda: self.txt_buscar.setText(""))
        self.txt_buscar.textChanged.connect(self.cargar_productos)
        busq_layout.addWidget(lbl_buscar)
        busq_layout.addWidget(self.txt_buscar, 1)
        busq_layout.addWidget(btn_limpiar)

        self.tabla = QTableWidget()

        self.tabla.setColumnCount(7)

        self.tabla.setHorizontalHeaderLabels([

            "ID", "Codigo", "Nombre", "Descripcion", "Precio Compra", "Precio Venta", "Stock"

        ])

        self.tabla.horizontalHeader().setStretchLastSection(True)

        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)



        btn_editar = QPushButton("Editar Producto")

        btn_editar.clicked.connect(self.editar_producto)
        btn_agregar = QPushButton("Agregar Producto")
        btn_agregar.clicked.connect(self.abrir_dialogo_agregar_producto)

        btn_eliminar = QPushButton("Eliminar Producto")

        btn_eliminar.clicked.connect(self.eliminar_producto)



        layout.addLayout(busq_layout)
        layout.addWidget(self.tabla)

        layout.addWidget(btn_agregar)
        layout.addWidget(btn_editar)

        layout.addWidget(btn_eliminar)



        self.setLayout(layout)

    def abrir_dialogo_agregar_producto(self):
        dlg = VentanaAgregarProducto(self, on_saved=self.on_producto_guardado)
        dlg.exec_()

    def on_producto_guardado(self):
        self.cargar_productos()
        try:
            if self.parent() and hasattr(self.parent(), "actualizar_home_stats"):
                self.parent().actualizar_home_stats()
        except Exception:
            pass

    def cargar_productos(self):

        self.tabla.setRowCount(0)

        conn = db_connect()

        cursor = conn.cursor()

        filtro = ""
        try:
            filtro = (self.txt_buscar.text() or "").strip()
        except Exception:
            filtro = ""
        if filtro:
            like = f"%{filtro}%"
            cursor.execute(
                "SELECT id_producto, codigo, nombre, descripcion, precio_compra, precio_venta, stock "
                "FROM productos WHERE nombre LIKE ? OR codigo LIKE ? ORDER BY nombre",
                (like, like),
            )
        else:
            cursor.execute(
                "SELECT id_producto, codigo, nombre, descripcion, precio_compra, precio_venta, stock "
                "FROM productos ORDER BY nombre"
            )

        productos = cursor.fetchall()

        conn.close()



        for fila, prod in enumerate(productos):

            self.tabla.insertRow(fila)

            self.tabla.setItem(fila, 0, QTableWidgetItem(str(prod[0])))

            self.tabla.setItem(fila, 1, QTableWidgetItem(str(prod[1])))

            self.tabla.setItem(fila, 2, QTableWidgetItem(str(prod[2])))

            self.tabla.setItem(fila, 3, QTableWidgetItem(str(prod[3] or "")))

            try:

                pc = float(prod[4])

            except Exception:

                pc = 0.0

            try:

                pv = float(prod[5])

            except Exception:

                pv = 0.0

            self.tabla.setItem(fila, 4, QTableWidgetItem(f"{pc:.2f}"))

            self.tabla.setItem(fila, 5, QTableWidgetItem(f"{pv:.2f}"))

            self.tabla.setItem(fila, 6, QTableWidgetItem(str(prod[6])))

    def editar_producto(self):

        fila_seleccionada = self.tabla.currentRow()

        if fila_seleccionada == -1:

            QMessageBox.warning(self, "Advertencia", "Selecciona un producto para editar!")

            return



        # Obtener datos actuales

        id_producto = int(self.tabla.item(fila_seleccionada, 0).text())

        codigo = self.tabla.item(fila_seleccionada, 1).text()

        nombre = self.tabla.item(fila_seleccionada, 2).text()

        descripcion = self.tabla.item(fila_seleccionada, 3).text()

        precio_compra = float(self.tabla.item(fila_seleccionada, 4).text())

        precio_venta = float(self.tabla.item(fila_seleccionada, 5).text())

        stock = int(self.tabla.item(fila_seleccionada, 6).text())



        # Crear ventana de edición

        ventana_editar = QDialog(self)

        ventana_editar.setWindowTitle("Editar Producto")

        layout = QFormLayout()



        # Campos con datos actuales

        txt_codigo = QLineEdit(codigo)

        txt_nombre = QLineEdit(nombre)

        txt_descripcion = QLineEdit(descripcion)

        spn_precio_compra = QDoubleSpinBox()

        spn_precio_compra.setValue(precio_compra)

        spn_precio_compra.setRange(0.01, 999999.99)

        spn_precio_venta = QDoubleSpinBox()

        spn_precio_venta.setValue(precio_venta)

        spn_precio_venta.setRange(0.01, 999999.99)

        spn_stock = QSpinBox()

        spn_stock.setValue(stock)

        spn_stock.setRange(0, 9999)



        layout.addRow("Código:", txt_codigo)

        layout.addRow("Nombre:", txt_nombre)

        layout.addRow("Descripción:", txt_descripcion)

        layout.addRow("Precio Compra:", spn_precio_compra)

        layout.addRow("Precio Venta:", spn_precio_venta)

        layout.addRow("Stock:", spn_stock)



        # Botones

        btn_guardar = QPushButton("Guardar Cambios")

        btn_cancelar = QPushButton("Cancelar")

        layout.addRow(btn_guardar, btn_cancelar)



        def guardar_cambios():

            if not txt_codigo.text().strip() or not txt_nombre.text().strip():

                QMessageBox.warning(ventana_editar, "Error", "Código y nombre son obligatorios!")

                return

            try:

                conn = db_connect()

                cursor = conn.cursor()

                cursor.execute('''

                    UPDATE productos

                    SET codigo = ?, nombre = ?, descripcion = ?, precio_compra = ?, precio_venta = ?, stock = ?

                    WHERE id_producto = ?

                ''', (txt_codigo.text().strip(), txt_nombre.text().strip(), txt_descripcion.text().strip(),

                    spn_precio_compra.value(), spn_precio_venta.value(), spn_stock.value(), id_producto))

                conn.commit()

                conn.close()

                QMessageBox.information(ventana_editar, "Éxito", "Producto actualizado!")

                ventana_editar.close()

                self.cargar_productos()  # Actualizar tabla

            except sqlite3.IntegrityError:

                QMessageBox.critical(ventana_editar, "Error", "El código ya existe!")



        btn_guardar.clicked.connect(guardar_cambios)

        btn_cancelar.clicked.connect(ventana_editar.close)

        ventana_editar.setLayout(layout)

        ventana_editar.exec_()



    def eliminar_producto(self):

        fila_seleccionada = self.tabla.currentRow()

        if fila_seleccionada == -1:

            QMessageBox.warning(self, "Advertencia", "Selecciona un producto para eliminar!")

            return



        id_producto = int(self.tabla.item(fila_seleccionada, 0).text())

        nombre = self.tabla.item(fila_seleccionada, 2).text()



        confirmacion = QMessageBox.question(

            self, "Confirmar", f"¿Eliminar el producto '{nombre}'?",

            QMessageBox.Yes | QMessageBox.No

        )

        if confirmacion != QMessageBox.Yes:

            return



        try:

            conn = db_connect()

            cursor = conn.cursor()
            try:
                cursor.execute("SELECT COUNT(*) FROM detalle_venta WHERE id_producto = ?", (id_producto,))
                n_ventas = int(cursor.fetchone()[0] or 0)
            except Exception:
                n_ventas = 0
            try:
                cursor.execute("SELECT COUNT(*) FROM detalle_compras WHERE id_producto = ?", (id_producto,))
                n_compras = int(cursor.fetchone()[0] or 0)
            except Exception:
                n_compras = 0
            if n_ventas > 0 or n_compras > 0:
                conn.close()
                QMessageBox.warning(self, "Aviso", "No se puede eliminar un producto con ventas o compras registradas.")
                return

            cursor.execute("DELETE FROM productos WHERE id_producto = ?", (id_producto,))

            conn.commit()

            conn.close()

            QMessageBox.information(self, "Éxito", "Producto eliminado!")

            self.cargar_productos()  # Actualizar tabla

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo eliminar: {str(e)}")





# ===============================`r`n`r`n# VENTANA PRINCIPAL

# ===============================

class PanelClientes(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.parent_window = parent

        self.configurar_ui()

        self.cargar_clientes()



    def configurar_ui(self):

        layout = QVBoxLayout()

        self.tabla = QTableWidget()

        self.tabla.setColumnCount(7)

        self.tabla.setHorizontalHeaderLabels([

            "ID", "NIT/CI", "Nombre", "Codigo", "Telefono", "Email", "Direccion"

        ])

        self.tabla.horizontalHeader().setStretchLastSection(True)

        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)



        btns = QHBoxLayout()

        btn_agregar = QPushButton("Agregar")

        btn_editar = QPushButton("Editar")

        btn_eliminar = QPushButton("Eliminar")

        btn_volver = QPushButton("Volver")

        btn_agregar.clicked.connect(self.agregar_cliente)

        btn_editar.clicked.connect(self.editar_cliente)

        btn_eliminar.clicked.connect(self.eliminar_cliente)

        btn_volver.clicked.connect(self.volver_home)

        btns.addWidget(btn_agregar)

        btns.addWidget(btn_editar)

        btns.addWidget(btn_eliminar)

        btns.addStretch()

        btns.addWidget(btn_volver)



        layout.addWidget(self.tabla)

        layout.addLayout(btns)

        self.setLayout(layout)



    def volver_home(self):

        if self.parent_window and hasattr(self.parent_window, 'set_content') and hasattr(self.parent_window, 'home_widget'):

            self.parent_window.set_content(self.parent_window.home_widget)



    def cargar_clientes(self):

        self.tabla.setRowCount(0)

        conn = db_connect()

        cur = conn.cursor()

        cur.execute("SELECT id_cliente, nit_ci_cex, nombre_razon_social, codigo_cliente, telefono, email, direccion FROM clientes ORDER BY nombre_razon_social")

        rows = cur.fetchall()

        conn.close()

        for i, r in enumerate(rows):

            self.tabla.insertRow(i)

            for c, v in enumerate(r):

                self.tabla.setItem(i, c, QTableWidgetItem(str(v or "")))



    def _dialog_cliente(self, data=None):

        dlg = QDialog(self)

        dlg.setWindowTitle("Cliente")

        form = QFormLayout()

        txt_nit = QLineEdit(data.get("nit", "") if data else "")

        txt_nombre = QLineEdit(data.get("nombre", "") if data else "")

        txt_codigo = QLineEdit(data.get("codigo", "") if data else "")

        txt_tel = QLineEdit(data.get("telefono", "") if data else "")

        txt_email = QLineEdit(data.get("email", "") if data else "")

        txt_dir = QLineEdit(data.get("direccion", "") if data else "")

        form.addRow("NIT/CI:", txt_nit)

        form.addRow("Nombre:", txt_nombre)

        form.addRow("Codigo:", txt_codigo)

        form.addRow("Telefono:", txt_tel)

        form.addRow("Email:", txt_email)

        form.addRow("Direccion:", txt_dir)

        btns = QHBoxLayout()

        b_ok = QPushButton("Guardar")

        b_cancel = QPushButton("Cancelar")

        btns.addWidget(b_ok)

        btns.addWidget(b_cancel)

        form.addRow(btns)

        dlg.setLayout(form)

        res = {"ok": False}

        def do_ok():

            if not txt_nombre.text().strip():

                QMessageBox.warning(dlg, "Aviso", "El nombre es obligatorio")

                return

            res.update({

                "ok": True,

                "nit": txt_nit.text().strip(),

                "nombre": txt_nombre.text().strip(),

                "codigo": txt_codigo.text().strip(),

                "telefono": txt_tel.text().strip(),

                "email": txt_email.text().strip(),

                "direccion": txt_dir.text().strip(),

            })

            dlg.accept()

        b_ok.clicked.connect(do_ok)

        b_cancel.clicked.connect(dlg.reject)

        dlg.exec_()

        return res if res.get("ok") else None



    def agregar_cliente(self):

        data = self._dialog_cliente()

        if not data:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("""

                INSERT INTO clientes (nit_ci_cex, nombre_razon_social, codigo_cliente, telefono, email, direccion)

                VALUES (?, ?, ?, ?, ?, ?)

            """, (data["nit"], data["nombre"], data["codigo"], data["telefono"], data["email"], data["direccion"]))

            conn.commit()

            conn.close()

            self.cargar_clientes()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo guardar el cliente\n{e}")



    def editar_cliente(self):

        fila = self.tabla.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Aviso", "Selecciona un cliente")

            return

        id_cliente = int(self.tabla.item(fila, 0).text())

        data = {

            "nit": self.tabla.item(fila, 1).text(),

            "nombre": self.tabla.item(fila, 2).text(),

            "codigo": self.tabla.item(fila, 3).text(),

            "telefono": self.tabla.item(fila, 4).text(),

            "email": self.tabla.item(fila, 5).text(),

            "direccion": self.tabla.item(fila, 6).text(),

        }

        new_data = self._dialog_cliente(data)

        if not new_data:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("""

                UPDATE clientes

                SET nit_ci_cex = ?, nombre_razon_social = ?, codigo_cliente = ?, telefono = ?, email = ?, direccion = ?

                WHERE id_cliente = ?

            """, (new_data["nit"], new_data["nombre"], new_data["codigo"], new_data["telefono"], new_data["email"], new_data["direccion"], id_cliente))

            conn.commit()

            conn.close()

            self.cargar_clientes()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo actualizar el cliente\n{e}")



    def eliminar_cliente(self):

        fila = self.tabla.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Aviso", "Selecciona un cliente")

            return

        id_cliente = int(self.tabla.item(fila, 0).text())

        nombre = self.tabla.item(fila, 2).text()

        if QMessageBox.question(self, "Confirmar", f"Eliminar cliente '{nombre}'?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("DELETE FROM clientes WHERE id_cliente = ?", (id_cliente,))

            conn.commit()

            conn.close()

            self.cargar_clientes()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo eliminar el cliente\n{e}")



class PanelCompras(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.parent_window = parent

        self.configurar_ui()

        self.cargar_compras()



    def configurar_ui(self):

        layout = QVBoxLayout()

        self.tabla = QTableWidget()

        self.tabla.setColumnCount(5)

        self.tabla.setHorizontalHeaderLabels([

            "ID", "Fecha", "Proveedor", "Total", "Observaciones"

        ])

        self.tabla.horizontalHeader().setStretchLastSection(True)

        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)



        btns = QHBoxLayout()

        btn_agregar = QPushButton("Agregar")
        btn_editar = QPushButton("Editar")
        btn_eliminar = QPushButton("Eliminar")
        btn_ver_detalle = QPushButton("Ver Detalle")
        btn_agregar_detalle = QPushButton("Agregar Detalle")
        btn_volver = QPushButton("Volver")

        btn_agregar.clicked.connect(self.agregar_compra)

        btn_editar.clicked.connect(self.editar_compra)

        btn_eliminar.clicked.connect(self.eliminar_compra)
        btn_ver_detalle.clicked.connect(self.ver_detalle_compra)
        btn_agregar_detalle.clicked.connect(self.agregar_detalle_compra)

        btn_volver.clicked.connect(self.volver_home)

        btns.addWidget(btn_agregar)

        btns.addWidget(btn_editar)

        btns.addWidget(btn_eliminar)
        btns.addWidget(btn_ver_detalle)
        btns.addWidget(btn_agregar_detalle)

        btns.addStretch()

        btns.addWidget(btn_volver)



        layout.addWidget(self.tabla)

        layout.addLayout(btns)

        self.setLayout(layout)



    def volver_home(self):

        if self.parent_window and hasattr(self.parent_window, 'set_content') and hasattr(self.parent_window, 'home_widget'):

            self.parent_window.set_content(self.parent_window.home_widget)



    def cargar_compras(self):

        self.tabla.setRowCount(0)

        conn = db_connect()

        cur = conn.cursor()

        cur.execute("SELECT id_compra, fecha, proveedor, total_compra, observaciones FROM compras ORDER BY fecha DESC")

        rows = cur.fetchall()

        conn.close()

        for i, r in enumerate(rows):

            self.tabla.insertRow(i)

            for c, v in enumerate(r):

                if c == 3:

                    try:

                        v = f"{float(v or 0):.2f}"

                    except Exception:

                        v = "0.00"

                self.tabla.setItem(i, c, QTableWidgetItem(str(v or "")))

    def _ensure_detalle_compras(self):
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute('''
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
            ''')
            # migrar columnas si la tabla ya existia
            cur.execute("PRAGMA table_info('detalle_compras')")
            cols = {r[1] for r in cur.fetchall()}
            if "tipo_empaque" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN tipo_empaque TEXT")
            if "cajas" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN cajas INTEGER DEFAULT 0")
            if "unidades_por_caja" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN unidades_por_caja INTEGER DEFAULT 0")
            if "unidades_sueltas" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN unidades_sueltas INTEGER DEFAULT 0")
            if "total_unidades" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN total_unidades INTEGER DEFAULT 0")
            if "precio_unitario" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN precio_unitario REAL DEFAULT 0")
            if "precio_caja" not in cols:
                cur.execute("ALTER TABLE detalle_compras ADD COLUMN precio_caja REAL DEFAULT 0")
            conn.commit()
            conn.close()
        except Exception:
            pass

    def _calc_detalle_compra(self, cajas, unid_caja, unid_sueltas, precio_unit, precio_caja):
        total_unidades = (cajas * unid_caja) + unid_sueltas
        precio_unit_final = 0.0
        if precio_caja > 0 and unid_caja > 0:
            precio_unit_final = float(precio_caja) / float(unid_caja)
        else:
            precio_unit_final = float(precio_unit or 0)
        subtotal = float(total_unidades) * float(precio_unit_final)
        return total_unidades, precio_unit_final, subtotal

    def _recalcular_total_compra(self, id_compra):
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("SELECT SUM(subtotal) FROM detalle_compras WHERE id_compra = ?", (id_compra,))
            row = cur.fetchone()
            total = float(row[0] or 0.0) if row else 0.0
            cur.execute("UPDATE compras SET total_compra = ? WHERE id_compra = ?", (total, id_compra))
            conn.commit()
            conn.close()
        except Exception:
            pass

    def ver_detalle_compra(self):
        fila = self.tabla.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona una compra")
            return
        id_compra = int(self.tabla.item(fila, 0).text())
        self._ensure_detalle_compras()

        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("PRAGMA table_info('detalle_compras')")
            dcols = {r[1] for r in cur.fetchall()}
            if "cajas" in dcols:
                cur.execute('''
                    SELECT dc.id_detalle_compra, p.codigo, p.nombre, dc.tipo_empaque,
                           dc.cajas, dc.unidades_por_caja, dc.unidades_sueltas,
                           dc.total_unidades, dc.precio_unitario, dc.precio_caja, dc.subtotal
                    FROM detalle_compras dc
                    LEFT JOIN productos p ON dc.id_producto = p.id_producto
                    WHERE dc.id_compra = ?
                ''', (id_compra,))
            else:
                cur.execute('''
                    SELECT dc.id_detalle_compra, p.codigo, p.nombre,
                           dc.cantidad, dc.costo_unitario, dc.subtotal, dc.cantidad_unidades
                    FROM detalle_compras dc
                    LEFT JOIN productos p ON dc.id_producto = p.id_producto
                    WHERE dc.id_compra = ?
                ''', (id_compra,))
            rows = cur.fetchall()
            conn.close()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo cargar detalle:\n{e}")
            return

        dlg = QDialog(self)
        dlg.setWindowTitle(f"Detalle de Compra #{id_compra}")
        dlg.setGeometry(220, 220, 800, 500)
        layout = QVBoxLayout()
        tabla = QTableWidget()
        if rows and len(rows[0]) == 11:
            tabla.setColumnCount(11)
            tabla.setHorizontalHeaderLabels([
                "ID", "Codigo", "Producto", "Empaque", "Cajas", "Unid/Caja",
                "Unid Sueltas", "Total Unid", "Precio Unit.", "Precio Caja", "Subtotal"
            ])
        else:
            tabla.setColumnCount(7)
            tabla.setHorizontalHeaderLabels(["ID", "Codigo", "Producto", "Cantidad", "Costo Unit.", "Subtotal", "Unidades"])
        tabla.horizontalHeader().setStretchLastSection(True)
        tabla.setItemDelegateForColumn(3, IntSpinBoxDelegate())

        for i, r in enumerate(rows):
            tabla.insertRow(i)
            for c, v in enumerate(r):
                if len(r) == 11:
                    if c in (8, 9, 10) and v is not None:
                        try:
                            v = f"{float(v):.2f}"
                        except Exception:
                            pass
                elif c in (3, 4, 5) and v is not None:
                    try:
                        v = f"{float(v):.2f}"
                    except Exception:
                        pass
                tabla.setItem(i, c, QTableWidgetItem(str(v or "")))

        layout.addWidget(tabla)
        btns = QHBoxLayout()
        btn_editar = QPushButton("Editar Detalle")
        btn_eliminar = QPushButton("Eliminar Detalle")
        btn_cerrar = QPushButton("Cerrar")
        btns.addWidget(btn_editar)
        btns.addWidget(btn_eliminar)
        btns.addStretch()
        btns.addWidget(btn_cerrar)
        layout.addLayout(btns)
        btn_cerrar.clicked.connect(dlg.accept)
        btn_editar.clicked.connect(lambda: self.editar_detalle_compra(id_compra, tabla, dlg))
        btn_eliminar.clicked.connect(lambda: self.eliminar_detalle_compra(id_compra, tabla, dlg))
        dlg.setLayout(layout)
        dlg.exec_()

    def eliminar_detalle_compra(self, id_compra, tabla, parent_dlg=None):
        fila = tabla.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona un detalle")
            return
        try:
            id_detalle = int(tabla.item(fila, 0).text())
        except Exception:
            QMessageBox.warning(self, "Aviso", "Detalle invalido")
            return

        if QMessageBox.question(
            self,
            "Confirmar",
            "Eliminar este detalle de compra? Esto descontara unidades del inventario.",
            QMessageBox.Yes | QMessageBox.No,
        ) != QMessageBox.Yes:
            return

        conn = None
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("PRAGMA table_info('detalle_compras')")
            dcols = {r[1] for r in cur.fetchall()}
            unidades_col = "total_unidades" if "total_unidades" in dcols else ("cantidad_unidades" if "cantidad_unidades" in dcols else "cantidad")
            cur.execute(
                f"SELECT id_producto, COALESCE({unidades_col}, 0) FROM detalle_compras WHERE id_detalle_compra = ?",
                (id_detalle,),
            )
            row = cur.fetchone()
            if not row:
                raise Exception("Detalle no encontrado")
            id_producto, unidades = row
            unidades = int(float(unidades or 0))
            if unidades <= 0:
                raise Exception("Unidades del detalle invalidas")

            cur.execute("SELECT stock FROM productos WHERE id_producto = ?", (id_producto,))
            prow = cur.fetchone()
            stock_actual = float(prow[0] or 0.0) if prow else 0.0
            if stock_actual < unidades:
                raise Exception(
                    f"No se puede eliminar: stock actual ({stock_actual:.0f}) menor que unidades del detalle ({unidades})."
                )

            cur.execute("UPDATE productos SET stock = stock - ? WHERE id_producto = ?", (unidades, id_producto))
            cur.execute("DELETE FROM detalle_compras WHERE id_detalle_compra = ?", (id_detalle,))
            conn.commit()
            self._recalcular_total_compra(id_compra)
            self.cargar_compras()
            try:
                self.ver_detalle_compra()
            except Exception:
                pass
            if parent_dlg is not None:
                parent_dlg.close()
        except Exception as e:
            if conn is not None:
                try:
                    conn.rollback()
                except Exception:
                    pass
            QMessageBox.critical(self, "Error", f"No se pudo eliminar detalle:\n{e}")
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    def editar_detalle_compra(self, id_compra, tabla, parent_dlg=None):
        fila = tabla.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona un detalle")
            return
        try:
            id_detalle = int(tabla.item(fila, 0).text())
        except Exception:
            QMessageBox.warning(self, "Aviso", "Detalle inválido")
            return

        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("PRAGMA table_info('detalle_compras')")
            dcols = {r[1] for r in cur.fetchall()}
            if "cajas" not in dcols:
                conn.close()
                QMessageBox.warning(self, "Aviso", "Esta base no soporta edición por cajas.")
                return
            cur.execute("""
                SELECT id_producto, tipo_empaque, cajas, unidades_por_caja, unidades_sueltas,
                       total_unidades, precio_unitario, precio_caja
                FROM detalle_compras
                WHERE id_detalle_compra = ?
            """, (id_detalle,))
            row = cur.fetchone()
            conn.close()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo cargar detalle:\n{e}")
            return

        if not row:
            QMessageBox.warning(self, "Aviso", "Detalle no encontrado")
            return

        id_producto, tipo_empaque, cajas, unid_caja, unid_sueltas, total_unidades_old, precio_unit_old, precio_caja_old = row

        dlg = QDialog(self)
        dlg.setWindowTitle("Editar Detalle de Compra")
        form = QFormLayout()

        cmb_empaque = QComboBox()
        cmb_empaque.addItems(["Caja", "Paquete", "Unidad"])
        if tipo_empaque:
            idx = cmb_empaque.findText(str(tipo_empaque))
            if idx >= 0:
                cmb_empaque.setCurrentIndex(idx)

        spin_cajas = QSpinBox()
        spin_cajas.setRange(0, 9999999)
        spin_cajas.setValue(int(cajas or 0))
        spin_unid_caja = QSpinBox()
        spin_unid_caja.setRange(0, 9999999)
        spin_unid_caja.setValue(int(unid_caja or 0))
        spin_unid_sueltas = QSpinBox()
        spin_unid_sueltas.setRange(0, 9999999)
        spin_unid_sueltas.setValue(int(unid_sueltas or 0))

        spin_precio_unit = QDoubleSpinBox()
        spin_precio_unit.setDecimals(2)
        spin_precio_unit.setRange(0.01, 99999999)
        spin_precio_unit.setValue(float(precio_unit_old or 0))

        spin_precio_caja = QDoubleSpinBox()
        spin_precio_caja.setDecimals(2)
        spin_precio_caja.setRange(0.0, 99999999)
        spin_precio_caja.setValue(float(precio_caja_old or 0))

        lbl_total_unid = QLabel("Total unidades: 0")
        lbl_precio_unit = QLabel("Precio unitario usado: 0.00")
        lbl_subtotal = QLabel("Subtotal: 0.00")

        def refresh_preview():
            total_u, precio_unit_final, subtotal = self._calc_detalle_compra(
                int(spin_cajas.value()),
                int(spin_unid_caja.value()),
                int(spin_unid_sueltas.value()),
                float(spin_precio_unit.value()),
                float(spin_precio_caja.value()),
            )
            lbl_total_unid.setText(f"Total unidades: {total_u}")
            lbl_precio_unit.setText(f"Precio unitario usado: {precio_unit_final:.2f}")
            lbl_subtotal.setText(f"Subtotal: {subtotal:.2f}")

        for w in (spin_cajas, spin_unid_caja, spin_unid_sueltas, spin_precio_unit, spin_precio_caja):
            w.valueChanged.connect(refresh_preview)

        form.addRow("Empaque:", cmb_empaque)
        form.addRow("Cajas:", spin_cajas)
        form.addRow("Unid por caja:", spin_unid_caja)
        form.addRow("Unid/paquetes sueltos:", spin_unid_sueltas)
        form.addRow("Precio por unidad/paquete:", spin_precio_unit)
        form.addRow("Precio por caja (opcional):", spin_precio_caja)
        form.addRow(lbl_total_unid)
        form.addRow(lbl_precio_unit)
        form.addRow(lbl_subtotal)

        btns = QHBoxLayout()
        b_ok = QPushButton("Guardar")
        b_cancel = QPushButton("Cancelar")
        btns.addWidget(b_ok)
        btns.addWidget(b_cancel)
        form.addRow(btns)
        dlg.setLayout(form)

        def do_save():
            cajas_n = int(spin_cajas.value())
            unid_caja_n = int(spin_unid_caja.value())
            unid_sueltas_n = int(spin_unid_sueltas.value())
            precio_unit_n = float(spin_precio_unit.value())
            precio_caja_n = float(spin_precio_caja.value())
            total_u, precio_unit_final, subtotal = self._calc_detalle_compra(
                cajas_n, unid_caja_n, unid_sueltas_n, precio_unit_n, precio_caja_n
            )
            if total_u <= 0 or precio_unit_final <= 0:
                QMessageBox.warning(dlg, "Aviso", "Completa los datos correctamente")
                return
            delta = int(total_u) - int(total_unidades_old or 0)
            conn = None
            try:
                conn = db_connect()
                cur = conn.cursor()
                cur.execute("""
                    UPDATE detalle_compras
                    SET tipo_empaque = ?, cajas = ?, unidades_por_caja = ?, unidades_sueltas = ?,
                        total_unidades = ?, precio_unitario = ?, precio_caja = ?, cantidad = ?, costo_unitario = ?,
                        subtotal = ?, cantidad_unidades = ?
                    WHERE id_detalle_compra = ?
                """, (
                    cmb_empaque.currentText(), cajas_n, unid_caja_n, unid_sueltas_n,
                    total_u, precio_unit_final, precio_caja_n, total_u, precio_unit_final,
                    subtotal, total_u, id_detalle
                ))
                cur.execute("SELECT stock, costo_unitario, precio_compra FROM productos WHERE id_producto = ?", (id_producto,))
                prow = cur.fetchone()
                if prow:
                    stock_actual, costo_actual, compra_actual = prow
                    try:
                        stock_actual = float(stock_actual or 0.0)
                    except Exception:
                        stock_actual = 0.0
                    try:
                        costo_base = float(costo_actual or 0.0)
                    except Exception:
                        costo_base = 0.0
                    if costo_base <= 0:
                        try:
                            costo_base = float(compra_actual or 0.0)
                        except Exception:
                            costo_base = 0.0
                    if costo_base <= 0:
                        costo_base = float(precio_unit_final or 0.0)

                    unidades_previas = float(total_unidades_old or 0.0)
                    stock_base = stock_actual - unidades_previas
                    if stock_base < 0:
                        stock_base = 0.0

                    new_cost = compute_weighted_cost(stock_base, costo_base, total_u, precio_unit_final)
                    stock_nuevo = stock_base + float(total_u or 0.0)
                    cur.execute(
                        "UPDATE productos SET stock = ?, costo_unitario = ?, precio_compra = ? WHERE id_producto = ?",
                        (stock_nuevo, new_cost, precio_unit_final, id_producto),
                    )
                else:
                    cur.execute("UPDATE productos SET stock = stock + ? WHERE id_producto = ?", (delta, id_producto))
                conn.commit()
                self._recalcular_total_compra(id_compra)
                self.cargar_compras()
                try:
                    self.ver_detalle_compra()
                except Exception:
                    pass
                dlg.accept()
                if parent_dlg is not None:
                    parent_dlg.close()
            except Exception as e:
                if conn is not None:
                    try:
                        conn.rollback()
                    except Exception:
                        pass
                QMessageBox.critical(dlg, "Error", f"No se pudo guardar:\n{e}")
            finally:
                if conn is not None:
                    try:
                        conn.close()
                    except Exception:
                        pass

        b_ok.clicked.connect(do_save)
        b_cancel.clicked.connect(dlg.reject)
        refresh_preview()
        dlg.exec_()

    def agregar_detalle_compra(self):
        fila = self.tabla.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona una compra")
            return
        id_compra = int(self.tabla.item(fila, 0).text())
        self._ensure_detalle_compras()

        dlg = QDialog(self)
        dlg.setWindowTitle("Agregar Detalle de Compra")
        form = QFormLayout()

        combo = QComboBox()
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("SELECT id_producto, codigo, nombre FROM productos ORDER BY nombre")
            prods = cur.fetchall()
            conn.close()
        except Exception:
            prods = []

        for p in prods:
            pid, cod, nombre = p
            combo.addItem(f"{cod} - {nombre}", pid)

        cmb_empaque = QComboBox()
        cmb_empaque.addItems(["Caja", "Paquete", "Unidad"])

        spin_cajas = QSpinBox()
        spin_cajas.setRange(0, 9999999)
        spin_unid_caja = QSpinBox()
        spin_unid_caja.setRange(0, 9999999)
        spin_unid_sueltas = QSpinBox()
        spin_unid_sueltas.setRange(0, 9999999)
        spin_precio_unit = QDoubleSpinBox()
        spin_precio_unit.setDecimals(2)
        spin_precio_unit.setRange(0.01, 99999999)

        spin_precio_caja = QDoubleSpinBox()
        spin_precio_caja.setDecimals(2)
        spin_precio_caja.setRange(0.0, 99999999)

        lbl_total_unid = QLabel("Total unidades: 0")
        lbl_precio_unit = QLabel("Precio unitario usado: 0.00")
        lbl_subtotal = QLabel("Subtotal: 0.00")

        def refresh_preview():
            total_u, precio_unit_final, subtotal = self._calc_detalle_compra(
                int(spin_cajas.value()),
                int(spin_unid_caja.value()),
                int(spin_unid_sueltas.value()),
                float(spin_precio_unit.value()),
                float(spin_precio_caja.value()),
            )
            lbl_total_unid.setText(f"Total unidades: {total_u}")
            lbl_precio_unit.setText(f"Precio unitario usado: {precio_unit_final:.2f}")
            lbl_subtotal.setText(f"Subtotal: {subtotal:.2f}")

        for w in (spin_cajas, spin_unid_caja, spin_unid_sueltas, spin_precio_unit, spin_precio_caja):
            w.valueChanged.connect(refresh_preview)

        form.addRow("Producto:", combo)
        form.addRow("Empaque:", cmb_empaque)
        form.addRow("Cajas:", spin_cajas)
        form.addRow("Unid por caja:", spin_unid_caja)
        form.addRow("Unid/paquetes sueltos:", spin_unid_sueltas)
        form.addRow("Precio por unidad/paquete:", spin_precio_unit)
        form.addRow("Precio por caja (opcional):", spin_precio_caja)
        form.addRow(lbl_total_unid)
        form.addRow(lbl_precio_unit)
        form.addRow(lbl_subtotal)

        btns2 = QHBoxLayout()
        b_ok = QPushButton("Guardar")
        b_cancel = QPushButton("Cancelar")
        btns2.addWidget(b_ok)
        btns2.addWidget(b_cancel)
        form.addRow(btns2)
        dlg.setLayout(form)

        def do_ok():
            pid = combo.currentData()
            cajas = int(spin_cajas.value())
            unid_caja = int(spin_unid_caja.value())
            unid_sueltas = int(spin_unid_sueltas.value())
            precio_unit = float(spin_precio_unit.value())
            precio_caja = float(spin_precio_caja.value())
            total_unidades, precio_unit_final, subtotal = self._calc_detalle_compra(
                cajas, unid_caja, unid_sueltas, precio_unit, precio_caja
            )
            if pid is None or total_unidades <= 0 or precio_unit_final <= 0:
                QMessageBox.warning(dlg, "Aviso", "Completa los datos correctamente")
                return
            try:
                conn = db_connect()
                cur = conn.cursor()
                cur.execute("PRAGMA table_info('detalle_compras')")
                dcols = {r[1] for r in cur.fetchall()}
                if "cajas" in dcols:
                    cur.execute('''
                        INSERT INTO detalle_compras (
                            id_compra, id_producto, tipo_empaque, cajas, unidades_por_caja, unidades_sueltas,
                            total_unidades, precio_unitario, precio_caja, cantidad, costo_unitario, subtotal, cantidad_unidades
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ''', (
                        id_compra, pid, cmb_empaque.currentText(), cajas, unid_caja, unid_sueltas,
                        total_unidades, precio_unit_final, precio_caja, total_unidades, precio_unit_final, subtotal, total_unidades
                    ))
                else:
                    cur.execute('''
                        INSERT INTO detalle_compras (id_compra, id_producto, cantidad, costo_unitario, subtotal, cantidad_unidades)
                        VALUES (?, ?, ?, ?, ?, ?)
                    ''', (id_compra, pid, float(total_unidades), precio_unit, subtotal, total_unidades))
                # Actualizar stock: por unidades totales
                cur.execute("SELECT stock, costo_unitario, precio_compra FROM productos WHERE id_producto = ?", (pid,))
                prow = cur.fetchone()
                if prow:
                    old_stock, old_costo, old_compra = prow
                    try:
                        old_cost = float(old_costo or 0.0)
                    except Exception:
                        old_cost = 0.0
                    if old_cost <= 0:
                        try:
                            old_cost = float(old_compra or 0.0)
                        except Exception:
                            old_cost = 0.0
                    new_cost = compute_weighted_cost(old_stock, old_cost, total_unidades, precio_unit_final)
                    cur.execute(
                        "UPDATE productos SET stock = stock + ?, costo_unitario = ?, precio_compra = ? WHERE id_producto = ?",
                        (total_unidades, new_cost, precio_unit_final, pid),
                    )
                else:
                    cur.execute("UPDATE productos SET stock = stock + ? WHERE id_producto = ?", (total_unidades, pid))
                conn.commit()
                conn.close()
                self._recalcular_total_compra(id_compra)
                self.cargar_compras()
                dlg.accept()
            except Exception as e:
                QMessageBox.critical(dlg, "Error", f"No se pudo guardar detalle:\n{e}")

        b_ok.clicked.connect(do_ok)
        b_cancel.clicked.connect(dlg.reject)
        refresh_preview()
        dlg.exec_()



    def _dialog_compra(self, data=None):

        dlg = QDialog(self)

        dlg.setWindowTitle("Compra")

        form = QFormLayout()

        dt_fecha = QDateEdit()

        dt_fecha.setCalendarPopup(True)

        dt_fecha.setDate(QDate.currentDate())

        if data and data.get("fecha"):

            try:

                dt_fecha.setDate(QDate.fromString(data["fecha"], "yyyy-MM-dd"))

            except Exception:

                pass

        txt_prov = QLineEdit(data.get("proveedor", "") if data else "")

        sp_total = QDoubleSpinBox()

        sp_total.setDecimals(2)

        sp_total.setRange(0, 999999999)

        if data and data.get("total") is not None:

            try:

                sp_total.setValue(float(data["total"]))

            except Exception:

                pass

        txt_obs = QLineEdit(data.get("observaciones", "") if data else "")

        form.addRow("Fecha:", dt_fecha)

        form.addRow("Proveedor:", txt_prov)

        form.addRow("Total:", sp_total)

        form.addRow("Observaciones:", txt_obs)

        btns = QHBoxLayout()

        b_ok = QPushButton("Guardar")

        b_cancel = QPushButton("Cancelar")

        btns.addWidget(b_ok)

        btns.addWidget(b_cancel)

        form.addRow(btns)

        dlg.setLayout(form)

        res = {"ok": False}

        def do_ok():

            res.update({

                "ok": True,

                "fecha": dt_fecha.date().toString("yyyy-MM-dd"),

                "proveedor": txt_prov.text().strip(),

                "total": sp_total.value(),

                "observaciones": txt_obs.text().strip(),

            })

            dlg.accept()

        b_ok.clicked.connect(do_ok)

        b_cancel.clicked.connect(dlg.reject)

        dlg.exec_()

        return res if res.get("ok") else None



    def agregar_compra(self):

        data = self._dialog_compra()

        if not data:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("""

                INSERT INTO compras (fecha, proveedor, total_compra, observaciones)

                VALUES (?, ?, ?, ?)

            """, (data["fecha"], data["proveedor"], data["total"], data["observaciones"]))

            conn.commit()

            conn.close()

            self.cargar_compras()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo guardar la compra\n{e}")



    def editar_compra(self):

        fila = self.tabla.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Aviso", "Selecciona una compra")

            return

        id_compra = int(self.tabla.item(fila, 0).text())

        data = {

            "fecha": self.tabla.item(fila, 1).text(),

            "proveedor": self.tabla.item(fila, 2).text(),

            "total": self.tabla.item(fila, 3).text(),

            "observaciones": self.tabla.item(fila, 4).text(),

        }

        new_data = self._dialog_compra(data)

        if not new_data:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("""

                UPDATE compras

                SET fecha = ?, proveedor = ?, total_compra = ?, observaciones = ?

                WHERE id_compra = ?

            """, (new_data["fecha"], new_data["proveedor"], new_data["total"], new_data["observaciones"], id_compra))

            try:
                cur.execute("SELECT COUNT(*) FROM detalle_compras WHERE id_compra = ?", (id_compra,))
                has_detalle = int(cur.fetchone()[0] or 0) > 0
            except Exception:
                has_detalle = False

            conn.commit()

            conn.close()

            if has_detalle:
                self._recalcular_total_compra(id_compra)
                QMessageBox.information(self, "Compra", "Total recalculado automáticamente según el detalle.")

            self.cargar_compras()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo actualizar la compra\n{e}")



    def eliminar_compra(self):

        fila = self.tabla.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Aviso", "Selecciona una compra")

            return

        id_compra = int(self.tabla.item(fila, 0).text())

        if QMessageBox.question(self, "Confirmar", "Eliminar la compra seleccionada?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()
            try:
                cur.execute("SELECT COUNT(*) FROM detalle_compras WHERE id_compra = ?", (id_compra,))
                n_det = int(cur.fetchone()[0] or 0)
            except Exception:
                n_det = 0
            if n_det > 0:
                conn.close()
                QMessageBox.warning(self, "Aviso", "No se puede eliminar una compra con detalles. Elimina los detalles primero.")
                return

            cur.execute("DELETE FROM compras WHERE id_compra = ?", (id_compra,))

            conn.commit()

            conn.close()

            self.cargar_compras()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo eliminar la compra\n{e}")



class PanelGastos(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.parent_window = parent

        self.configurar_ui()

        self.cargar_gastos()



    def configurar_ui(self):

        layout = QVBoxLayout()

        resumen_layout = QHBoxLayout()
        self.lbl_total_gastos = QLabel("Total de gasto = 0")
        resumen_layout.addWidget(self.lbl_total_gastos)
        resumen_layout.addStretch()
        layout.addLayout(resumen_layout)

        self.tabla = QTableWidget()

        self.tabla.setColumnCount(5)

        self.tabla.setHorizontalHeaderLabels([

            "ID", "Fecha", "Concepto", "Monto", "Categoria"

        ])

        self.tabla.horizontalHeader().setStretchLastSection(True)

        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)



        btns = QHBoxLayout()

        btn_agregar = QPushButton("Agregar")

        btn_editar = QPushButton("Editar")

        btn_eliminar = QPushButton("Eliminar")

        btn_volver = QPushButton("Volver")

        btn_agregar.clicked.connect(self.agregar_gasto)

        btn_editar.clicked.connect(self.editar_gasto)

        btn_eliminar.clicked.connect(self.eliminar_gasto)

        btn_volver.clicked.connect(self.volver_home)

        btns.addWidget(btn_agregar)

        btns.addWidget(btn_editar)

        btns.addWidget(btn_eliminar)

        btns.addStretch()

        btns.addWidget(btn_volver)



        layout.addWidget(self.tabla)

        layout.addLayout(btns)

        self.setLayout(layout)



    def volver_home(self):

        if self.parent_window and hasattr(self.parent_window, 'set_content') and hasattr(self.parent_window, 'home_widget'):

            self.parent_window.set_content(self.parent_window.home_widget)



    def cargar_gastos(self):

        self.tabla.setRowCount(0)

        conn = db_connect()

        cur = conn.cursor()

        cur.execute("SELECT id_gasto, fecha, concepto, monto, categoria FROM gastos ORDER BY fecha DESC")

        rows = cur.fetchall()

        conn.close()

        for i, r in enumerate(rows):

            self.tabla.insertRow(i)

            for c, v in enumerate(r):

                if c == 3:

                    try:

                        v = f"{float(v or 0):.2f}"

                    except Exception:

                        v = "0.00"

                self.tabla.setItem(i, c, QTableWidgetItem(str(v or "")))

        total_gastos = 0.0
        try:
            total_gastos = sum(float(r[3] or 0.0) for r in rows)
        except Exception:
            total_gastos = 0.0
        if hasattr(self, "lbl_total_gastos"):
            if float(total_gastos).is_integer():
                total_txt = str(int(total_gastos))
            else:
                total_txt = f"{total_gastos:.2f}"
            self.lbl_total_gastos.setText(f"Total de gasto = {total_txt}")
        try:
            if self.parent_window and hasattr(self.parent_window, "actualizar_home_stats"):
                self.parent_window.actualizar_home_stats()
        except Exception:
            pass



    def _dialog_gasto(self, data=None):

        dlg = QDialog(self)

        dlg.setWindowTitle("Gasto")

        form = QFormLayout()

        dt_fecha = QDateEdit()

        dt_fecha.setCalendarPopup(True)

        dt_fecha.setDate(QDate.currentDate())

        if data and data.get("fecha"):

            try:

                dt_fecha.setDate(QDate.fromString(data["fecha"], "yyyy-MM-dd"))

            except Exception:

                pass

        txt_conc = QLineEdit(data.get("concepto", "") if data else "")

        sp_monto = QDoubleSpinBox()

        sp_monto.setDecimals(2)

        sp_monto.setRange(0, 999999999)

        if data and data.get("monto") is not None:

            try:

                sp_monto.setValue(float(data["monto"]))

            except Exception:

                pass

        txt_cat = QLineEdit(data.get("categoria", "") if data else "")

        form.addRow("Fecha:", dt_fecha)

        form.addRow("Concepto:", txt_conc)

        form.addRow("Monto:", sp_monto)

        form.addRow("Categoria:", txt_cat)

        btns = QHBoxLayout()

        b_ok = QPushButton("Guardar")

        b_cancel = QPushButton("Cancelar")

        btns.addWidget(b_ok)

        btns.addWidget(b_cancel)

        form.addRow(btns)

        dlg.setLayout(form)

        res = {"ok": False}

        def do_ok():

            res.update({

                "ok": True,

                "fecha": dt_fecha.date().toString("yyyy-MM-dd"),

                "concepto": txt_conc.text().strip(),

                "monto": sp_monto.value(),

                "categoria": txt_cat.text().strip(),

            })

            dlg.accept()

        b_ok.clicked.connect(do_ok)

        b_cancel.clicked.connect(dlg.reject)

        dlg.exec_()

        return res if res.get("ok") else None



    def agregar_gasto(self):

        data = self._dialog_gasto()

        if not data:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("""

                INSERT INTO gastos (fecha, concepto, monto, categoria)

                VALUES (?, ?, ?, ?)

            """, (data["fecha"], data["concepto"], data["monto"], data["categoria"]))

            conn.commit()

            conn.close()

            self.cargar_gastos()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo guardar el gasto\n{e}")



    def editar_gasto(self):

        fila = self.tabla.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Aviso", "Selecciona un gasto")

            return

        id_gasto = int(self.tabla.item(fila, 0).text())

        data = {

            "fecha": self.tabla.item(fila, 1).text(),

            "concepto": self.tabla.item(fila, 2).text(),

            "monto": self.tabla.item(fila, 3).text(),

            "categoria": self.tabla.item(fila, 4).text(),

        }

        new_data = self._dialog_gasto(data)

        if not new_data:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("""

                UPDATE gastos

                SET fecha = ?, concepto = ?, monto = ?, categoria = ?

                WHERE id_gasto = ?

            """, (new_data["fecha"], new_data["concepto"], new_data["monto"], new_data["categoria"], id_gasto))

            conn.commit()

            conn.close()

            self.cargar_gastos()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo actualizar el gasto\n{e}")



    def eliminar_gasto(self):

        fila = self.tabla.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Aviso", "Selecciona un gasto")

            return

        id_gasto = int(self.tabla.item(fila, 0).text())

        if QMessageBox.question(self, "Confirmar", "Eliminar el gasto seleccionado?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:

            return

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("DELETE FROM gastos WHERE id_gasto = ?", (id_gasto,))

            conn.commit()

            conn.close()

            self.cargar_gastos()

        except Exception as e:

            QMessageBox.critical(self, "Error", f"No se pudo eliminar el gasto\n{e}")


class PanelActivosFijos(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.parent_window = parent

        self.configurar_ui()

        self.cargar_activos()

    def configurar_ui(self):

        layout = QVBoxLayout()

        resumen_layout = QHBoxLayout()
        self.lbl_total_activos = QLabel("Total invertido en activos = 0")
        resumen_layout.addWidget(self.lbl_total_activos)
        resumen_layout.addStretch()
        layout.addLayout(resumen_layout)

        self.tabla = QTableWidget()
        self.tabla.setColumnCount(10)
        self.tabla.setHorizontalHeaderLabels([
            "ID", "Codigo", "Nombre", "Categoria", "Cantidad",
            "Costo Unit.", "Costo Total", "Fecha Compra", "Estado", "Ubicacion"
        ])
        self.tabla.horizontalHeader().setStretchLastSection(True)
        self.tabla.setEditTriggers(QTableWidget.NoEditTriggers)

        btns = QHBoxLayout()
        btn_agregar = QPushButton("Agregar")
        btn_editar = QPushButton("Editar")
        btn_eliminar = QPushButton("Eliminar")
        btn_volver = QPushButton("Volver")

        btn_agregar.clicked.connect(self.agregar_activo)
        btn_editar.clicked.connect(self.editar_activo)
        btn_eliminar.clicked.connect(self.eliminar_activo)
        btn_volver.clicked.connect(self.volver_home)

        btns.addWidget(btn_agregar)
        btns.addWidget(btn_editar)
        btns.addWidget(btn_eliminar)
        btns.addStretch()
        btns.addWidget(btn_volver)

        layout.addWidget(self.tabla)
        layout.addLayout(btns)
        self.setLayout(layout)

    def volver_home(self):

        if self.parent_window and hasattr(self.parent_window, 'set_content') and hasattr(self.parent_window, 'home_widget'):

            self.parent_window.set_content(self.parent_window.home_widget)

    def _generar_codigo_activo(self):

        conn = None
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("SELECT COALESCE(MAX(id_activo), 0) + 1 FROM activos_fijos")
            nro = int(cur.fetchone()[0] or 1)
            return f"AF-{nro:04d}"
        except Exception:
            return "AF-0001"
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    def cargar_activos(self):

        self.tabla.setRowCount(0)

        conn = db_connect()
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id_activo, codigo, nombre, categoria, cantidad,
                   costo_unitario, costo_total, fecha_compra, estado, ubicacion
            FROM activos_fijos
            ORDER BY COALESCE(fecha_compra, '') DESC, id_activo DESC
            """
        )
        rows = cur.fetchall()
        conn.close()

        for i, r in enumerate(rows):
            self.tabla.insertRow(i)
            for c, v in enumerate(r):
                if c in (5, 6):
                    try:
                        v = f"{float(v or 0):.2f}"
                    except Exception:
                        v = "0.00"
                self.tabla.setItem(i, c, QTableWidgetItem(str(v or "")))

        total = 0.0
        try:
            total = sum(float(r[6] or 0.0) for r in rows)
        except Exception:
            total = 0.0
        if hasattr(self, "lbl_total_activos"):
            total_txt = str(int(total)) if float(total).is_integer() else f"{total:.2f}"
            self.lbl_total_activos.setText(f"Total invertido en activos = {total_txt}")

    def _dialog_activo(self, data=None):

        dlg = QDialog(self)
        dlg.setWindowTitle("Activo Fijo")
        form = QFormLayout()

        txt_codigo = QLineEdit((data or {}).get("codigo", self._generar_codigo_activo()))
        txt_nombre = QLineEdit((data or {}).get("nombre", ""))
        txt_categoria = QLineEdit((data or {}).get("categoria", ""))
        txt_descripcion = QLineEdit((data or {}).get("descripcion", ""))

        sp_cantidad = QSpinBox()
        sp_cantidad.setRange(1, 9999999)
        sp_cantidad.setValue(int((data or {}).get("cantidad", 1) or 1))

        sp_costo_unit = QDoubleSpinBox()
        sp_costo_unit.setDecimals(2)
        sp_costo_unit.setRange(0.0, 999999999)
        sp_costo_unit.setValue(float((data or {}).get("costo_unitario", 0.0) or 0.0))

        dt_fecha = QDateEdit()
        dt_fecha.setCalendarPopup(True)
        dt_fecha.setDate(QDate.currentDate())
        fecha_data = (data or {}).get("fecha_compra", "")
        if fecha_data:
            try:
                dt_fecha.setDate(QDate.fromString(str(fecha_data), "yyyy-MM-dd"))
            except Exception:
                pass

        txt_estado = QLineEdit((data or {}).get("estado", "ACTIVO"))
        txt_ubicacion = QLineEdit((data or {}).get("ubicacion", ""))
        txt_observaciones = QLineEdit((data or {}).get("observaciones", ""))

        lbl_total = QLabel("Costo total: 0.00")
        lbl_total.setStyleSheet("font-weight:700; color:#0E2A47")

        def refresh_total():
            total = float(sp_cantidad.value()) * float(sp_costo_unit.value())
            lbl_total.setText(f"Costo total: {total:.2f}")

        sp_cantidad.valueChanged.connect(refresh_total)
        sp_costo_unit.valueChanged.connect(refresh_total)

        form.addRow("Codigo:", txt_codigo)
        form.addRow("Nombre:", txt_nombre)
        form.addRow("Categoria:", txt_categoria)
        form.addRow("Descripcion:", txt_descripcion)
        form.addRow("Cantidad:", sp_cantidad)
        form.addRow("Costo Unitario:", sp_costo_unit)
        form.addRow("Fecha Compra:", dt_fecha)
        form.addRow("Estado:", txt_estado)
        form.addRow("Ubicacion:", txt_ubicacion)
        form.addRow("Observaciones:", txt_observaciones)
        form.addRow(lbl_total)

        btns = QHBoxLayout()
        b_ok = QPushButton("Guardar")
        b_cancel = QPushButton("Cancelar")
        btns.addWidget(b_ok)
        btns.addWidget(b_cancel)
        form.addRow(btns)
        dlg.setLayout(form)

        res = {"ok": False}

        def do_ok():
            codigo = txt_codigo.text().strip()
            nombre = txt_nombre.text().strip()
            if not codigo or not nombre:
                QMessageBox.warning(dlg, "Aviso", "Codigo y nombre son obligatorios.")
                return
            cantidad = int(sp_cantidad.value())
            costo_unitario = float(sp_costo_unit.value())
            costo_total = cantidad * costo_unitario
            res.update({
                "ok": True,
                "codigo": codigo,
                "nombre": nombre,
                "categoria": txt_categoria.text().strip(),
                "descripcion": txt_descripcion.text().strip(),
                "cantidad": cantidad,
                "costo_unitario": costo_unitario,
                "costo_total": costo_total,
                "fecha_compra": dt_fecha.date().toString("yyyy-MM-dd"),
                "estado": txt_estado.text().strip() or "ACTIVO",
                "ubicacion": txt_ubicacion.text().strip(),
                "observaciones": txt_observaciones.text().strip(),
            })
            dlg.accept()

        b_ok.clicked.connect(do_ok)
        b_cancel.clicked.connect(dlg.reject)
        refresh_total()
        dlg.exec_()
        return res if res.get("ok") else None

    def agregar_activo(self):

        data = self._dialog_activo()
        if not data:
            return

        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute(
                """
                INSERT INTO activos_fijos (
                    codigo, nombre, categoria, descripcion, cantidad, costo_unitario, costo_total,
                    fecha_compra, estado, ubicacion, observaciones
                )
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    data["codigo"], data["nombre"], data["categoria"], data["descripcion"],
                    data["cantidad"], data["costo_unitario"], data["costo_total"],
                    data["fecha_compra"], data["estado"], data["ubicacion"], data["observaciones"],
                ),
            )
            conn.commit()
            conn.close()
            self.cargar_activos()
        except sqlite3.IntegrityError:
            QMessageBox.warning(self, "Aviso", "El codigo de activo ya existe.")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo guardar el activo\n{e}")

    def editar_activo(self):

        fila = self.tabla.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona un activo")
            return

        id_activo = int(self.tabla.item(fila, 0).text())
        conn = None
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute(
                """
                SELECT codigo, nombre, categoria, descripcion, cantidad, costo_unitario,
                       fecha_compra, estado, ubicacion, observaciones
                FROM activos_fijos
                WHERE id_activo = ?
                """,
                (id_activo,),
            )
            row = cur.fetchone()
            conn.close()
            conn = None
            if not row:
                QMessageBox.warning(self, "Aviso", "Activo no encontrado")
                return
            data = {
                "codigo": row[0], "nombre": row[1], "categoria": row[2], "descripcion": row[3],
                "cantidad": row[4], "costo_unitario": row[5], "fecha_compra": row[6],
                "estado": row[7], "ubicacion": row[8], "observaciones": row[9],
            }
            new_data = self._dialog_activo(data)
            if not new_data:
                return

            conn = db_connect()
            cur = conn.cursor()
            cur.execute(
                """
                UPDATE activos_fijos
                SET codigo = ?, nombre = ?, categoria = ?, descripcion = ?, cantidad = ?,
                    costo_unitario = ?, costo_total = ?, fecha_compra = ?, estado = ?, ubicacion = ?, observaciones = ?
                WHERE id_activo = ?
                """,
                (
                    new_data["codigo"], new_data["nombre"], new_data["categoria"], new_data["descripcion"],
                    new_data["cantidad"], new_data["costo_unitario"], new_data["costo_total"],
                    new_data["fecha_compra"], new_data["estado"], new_data["ubicacion"], new_data["observaciones"],
                    id_activo,
                ),
            )
            conn.commit()
            conn.close()
            self.cargar_activos()
        except sqlite3.IntegrityError:
            QMessageBox.warning(self, "Aviso", "El codigo de activo ya existe.")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo actualizar el activo\n{e}")
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    def eliminar_activo(self):

        fila = self.tabla.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona un activo")
            return

        id_activo = int(self.tabla.item(fila, 0).text())
        if QMessageBox.question(self, "Confirmar", "Eliminar el activo seleccionado?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return

        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("DELETE FROM activos_fijos WHERE id_activo = ?", (id_activo,))
            conn.commit()
            conn.close()
            self.cargar_activos()
        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo eliminar el activo\n{e}")


class VentanaPrincipal(QMainWindow):

    def __init__(self):

        super().__init__()

        self.configurar_ventana()

        self.configurar_menu()

        self.configurar_contenido()



    def configurar_ventana(self):

        self.setWindowTitle("Sistema de Ventas e Inventario")

        self.setGeometry(100, 100, 800, 600)



    def configurar_menu(self):

        barra_menu = self.menuBar()



        # Menú Archivo

        menu_archivo = barra_menu.addMenu("Archivo")

        accion_importar_excel = QAction("Importar desde Excel", self)

        accion_importar_excel.triggered.connect(self.abrir_importar_excel)

        menu_archivo.addAction(accion_importar_excel)

        accion_importar_mapear = QAction("Importar (mapear a productos)", self)

        accion_importar_mapear.triggered.connect(self.abrir_importar_generar)

        menu_archivo.addAction(accion_importar_mapear)

        accion_salir = QAction("Salir", self)

        accion_salir.triggered.connect(self.close)

        menu_archivo.addAction(accion_salir)



        # Menú Inventario

        menu_inventario = barra_menu.addMenu("Inventario")



        accion_ver_productos = QAction("Ver / Editar Productos", self)

        accion_ver_productos.triggered.connect(self.abrir_ver_productos)



        menu_inventario.addAction(accion_ver_productos)

        accion_activos_fijos = QAction("Activos Fijos", self)

        accion_activos_fijos.triggered.connect(self.abrir_activos_fijos)

        menu_inventario.addAction(accion_activos_fijos)

        accion_exportar_productos = QAction("Exportar Productos a Excel", self)

        accion_exportar_productos.triggered.connect(self.abrir_exportar_excel)

        menu_inventario.addAction(accion_exportar_productos)



        # Menú Ventas

        accion_ver_ventas = QAction("Historial de Ventas", self)

        menu_ventas = barra_menu.addMenu("Ventas")

        accion_ver_ventas.triggered.connect(self.abrir_historial_ventas)

        menu_ventas.addAction(accion_ver_ventas)

        accion_nueva_venta = QAction("Nueva Venta", self)

        accion_nueva_venta.triggered.connect(self.abrir_nueva_venta)

        menu_ventas.addAction(accion_nueva_venta)

        # Ocultar la barra de menú superior: usamos la barra lateral

        try:

            self.menuBar().setVisible(False)

        except Exception:

            pass



    def configurar_contenido(self):

        # Contenedor principal con sidebar y área de contenido

        main_container = QWidget(self)

        main_layout_v = QVBoxLayout()



        # Encabezado con título "Tienda GuPa" en colores

        header = QLabel()

        header_html = self.generar_titulo_colores()

        header.setText(header_html)

        header.setAlignment(Qt.AlignCenter)

        header.setStyleSheet('padding: 16px;')

        main_layout_v.addWidget(header)



        # Contenedor de sidebar + contenido

        contenedor_sidebar_content = QWidget()

        main_layout = QHBoxLayout()



        # Sidebar

        sidebar = QFrame()
        sidebar.setObjectName("sidebar")

        sidebar.setFixedWidth(200)

        sidebar_layout = QVBoxLayout()

        logo = QLabel()

        # Intentar cargar un logo si existe en el directorio del proyecto

        try:

            pix = QPixmap('ico.ico')

            if not pix.isNull():

                logo.setPixmap(pix.scaledToWidth(120))

        except Exception:

            pass

        logo.setAlignment(Qt.AlignCenter)

        sidebar_layout.addWidget(logo)



        btn_home = QPushButton('Inicio')

        btn_home.clicked.connect(lambda: self.set_content(self.home_widget, "Inicio"))

        btn_ver = QPushButton('Ver Productos')

        btn_ver.clicked.connect(self.abrir_ver_productos)

        btn_clientes = QPushButton('Clientes')

        btn_clientes.clicked.connect(self.abrir_ver_clientes)

        btn_compras = QPushButton('Compras')

        btn_compras.clicked.connect(self.abrir_compras)

        btn_activos = QPushButton('Activos Fijos')

        btn_activos.clicked.connect(self.abrir_activos_fijos)

        btn_gastos = QPushButton('Gastos')

        btn_gastos.clicked.connect(self.abrir_gastos)

        btn_nueva_venta = QPushButton('Nueva Venta')

        btn_nueva_venta.clicked.connect(self.abrir_nueva_venta)

        btn_historial = QPushButton('Historial Ventas')

        btn_historial.clicked.connect(self.abrir_historial_ventas)

        btn_exportar = QPushButton('Exportar Productos')

        btn_exportar.clicked.connect(self.abrir_exportar_excel)

        for w in (btn_home, btn_ver, btn_clientes, btn_compras, btn_activos, btn_gastos, btn_nueva_venta, btn_historial, btn_exportar):
            w.setProperty("navButton", True)

            sidebar_layout.addWidget(w)

        # Referencias para estado visual activo de navegación
        self.nav_buttons = {
            "Inicio": btn_home,
            "Productos": btn_ver,
            "Clientes": btn_clientes,
            "Compras": btn_compras,
            "Activos Fijos": btn_activos,
            "Gastos": btn_gastos,
            "Nueva Venta": btn_nueva_venta,
            "Historial de Ventas": btn_historial,
        }



        sidebar_layout.addStretch()

        sidebar.setLayout(sidebar_layout)



        # Área de contenido (dinámica)

        self.home_widget = QWidget(self)
        self.home_widget.setObjectName("homeWidget")

        home_layout = QVBoxLayout()
        home_layout.setContentsMargins(6, 6, 6, 6)
        home_layout.setSpacing(12)

        titulo = QLabel('Resumen General')

        titulo.setObjectName('titleLabel')

        titulo.setAlignment(Qt.AlignCenter)

        home_layout.addWidget(titulo)

        hero = QFrame()
        hero.setObjectName("homeHero")
        hero_layout = QVBoxLayout()
        hero_title = QLabel("Bienvenido a tu Sistema de Ventas")
        hero_title.setObjectName("heroTitle")
        hero_title.setAlignment(Qt.AlignCenter)
        hero_sub = QLabel("Controla inventario, compras, gastos y ventas desde un solo panel")
        hero_sub.setObjectName("heroSub")
        hero_sub.setAlignment(Qt.AlignCenter)
        hero_layout.addWidget(hero_title)
        hero_layout.addWidget(hero_sub)
        hero.setLayout(hero_layout)
        home_layout.addWidget(hero)



        # Estadísticas rápidas

        stats_layout = QHBoxLayout()
        stats_layout.setSpacing(10)



        def make_stat_card():

            frame = QFrame()
            frame.setObjectName("statCard")

            frame.setFrameShape(QFrame.StyledPanel)


            v = QVBoxLayout()

            label_val = QLabel('0')
            label_val.setObjectName("statValue")
            label_val.setAlignment(Qt.AlignCenter)


            label_desc = QLabel('Descripción')
            label_desc.setObjectName("statDesc")
            label_desc.setAlignment(Qt.AlignCenter)


            v.addWidget(label_val)

            v.addWidget(label_desc)

            frame.setLayout(v)

            return frame, label_val, label_desc



        card_total, self.lbl_total_ventas_valor, desc1 = make_stat_card()
        card_total.setProperty("cardType", "sales")

        desc1.setText('Total Ventas (Bs)')

        card_count, self.lbl_num_ventas_valor, desc2 = make_stat_card()
        card_count.setProperty("cardType", "count")

        desc2.setText('Número de Ventas')

        card_prod, self.lbl_num_productos_valor, desc3 = make_stat_card()
        card_prod.setProperty("cardType", "stock")

        desc3.setText('Productos en Inventario')



        # Añadir tarjetas para Costo total y Ganancia

        card_costo, self.lbl_costo_total_valor, desc4 = make_stat_card()
        card_costo.setProperty("cardType", "cost")

        desc4.setText('Costo Total (Bs)')

        card_gan, self.lbl_ganancia_total_valor, desc5 = make_stat_card()
        card_gan.setProperty("cardType", "profit")

        desc5.setText('Ganancia Total (Bs)')

        card_neta, self.lbl_ganancia_neta_valor, desc6 = make_stat_card()
        card_neta.setProperty("cardType", "profitNet")

        desc6.setText('Ganancia Neta (Bs)')

        card_gastos, self.lbl_gastos_total_valor, desc7 = make_stat_card()
        card_gastos.setProperty("cardType", "expenses")

        desc7.setText('Gastos Totales (Bs)')



        stats_layout.addWidget(card_total)

        stats_layout.addWidget(card_count)

        stats_layout.addWidget(card_prod)

        stats_layout.addWidget(card_costo)

        stats_layout.addWidget(card_gan)

        stats_layout.addWidget(card_neta)

        stats_layout.addWidget(card_gastos)

        home_layout.addLayout(stats_layout)

        quick_actions = QHBoxLayout()
        quick_actions.setSpacing(10)
        btn_q_venta = QPushButton("Ir a Nueva Venta")
        btn_q_venta.setProperty("quickAction", True)
        btn_q_venta.clicked.connect(self.abrir_nueva_venta)
        btn_q_productos = QPushButton("Ir a Productos")
        btn_q_productos.setProperty("quickAction", True)
        btn_q_productos.clicked.connect(self.abrir_ver_productos)
        btn_q_historial = QPushButton("Ir a Historial")
        btn_q_historial.setProperty("quickAction", True)
        btn_q_historial.clicked.connect(self.abrir_historial_ventas)
        quick_actions.addWidget(btn_q_venta)
        quick_actions.addWidget(btn_q_productos)
        quick_actions.addWidget(btn_q_historial)
        home_layout.addLayout(quick_actions)

        self.home_widget.setLayout(home_layout)



        self.content_area = QWidget(self)
        self.content_area.setObjectName("contentArea")
        self.page_title_label = QLabel("Inicio")
        self.page_title_label.setObjectName("pageTitle")
        self.page_title_label.setVisible(False)

        content_layout = QVBoxLayout()
        content_layout.setContentsMargins(18, 10, 18, 14)
        content_layout.setSpacing(12)
        content_layout.addWidget(self.page_title_label)
        content_layout.addWidget(self.home_widget)

        self.content_area.setLayout(content_layout)



        main_layout.addWidget(sidebar)

        main_layout.addWidget(self.content_area, 1)

        contenedor_sidebar_content.setLayout(main_layout)

        main_layout_v.addWidget(contenedor_sidebar_content, 1)



        main_container.setLayout(main_layout_v)

        self.setCentralWidget(main_container)



        # Actualizar estadísticas iniciales

        try:

            self.actualizar_home_stats()

        except Exception:

            pass



        # Aplicar estilo general

        self.page_title_label.setAlignment(Qt.AlignCenter)

        self.setStyleSheet("""
            QWidget {
                background: #F8F6F2;
                color: #1C2430;
                font-family: 'Segoe UI';
                font-size: 12px;
            }

            QLabel {
                background: transparent;
            }

            QFrame#sidebar {
                background: #0E2A47;
                border-radius: 14px;
                border: 1px solid #234569;
                padding: 10px;
            }

            QPushButton[navButton='true'] {
                background: #17395E;
                color: #F4F6F8;
                border: 1px solid #335A86;
                border-radius: 10px;
                text-align: left;
                font-weight: 700;
                padding: 10px 12px;
            }

            QPushButton[navButton='true']:hover {
                background: #1E4F80;
                border: 1px solid #4F83B8;
                color: #FFFFFF;
            }

            QPushButton[navButton='true']:pressed {
                background: #123456;
                border: 1px solid #123456;
            }

            QPushButton[navButton='true'][active='true'] {
                background: #E6A93C;
                color: #1F2A37;
                border: 1px solid #E6A93C;
            }

            QLabel#titleLabel {
                font-size: 30px;
                font-weight: 800;
                color: #0E2A47;
                padding: 6px 0 2px 0;
            }

            QFrame#homeHero {
                background: qlineargradient(x1:0, y1:0, x2:1, y2:1,
                    stop:0 #0f3c66, stop:0.55 #125281, stop:1 #1f6b9d);
                border: 1px solid #2f6c97;
                border-radius: 18px;
                padding: 22px;
            }

            QLabel#heroTitle {
                color: #FFFFFF;
                font-size: 28px;
                font-weight: 800;
            }

            QLabel#heroSub {
                color: #E7F2FC;
                font-size: 14px;
                font-weight: 600;
            }

            QLabel#pageTitle {
                font-size: 18px;
                font-weight: 700;
                color: #1C2430;
                qproperty-alignment: AlignCenter;
                padding: 10px 14px;
                background: #FAE9C8;
                border: 1px solid #E7C98B;
                border-radius: 10px;
                margin-bottom: 8px;
            }

            QWidget#contentArea, QWidget#homeWidget {
                background: transparent;
            }

            QFrame#statCard {
                background: #FFFFFF;
                border: 1px solid #E8E1D7;
                border-radius: 14px;
                padding: 14px;
                min-height: 102px;
            }

            QFrame#statCard[cardType='sales'] {
                background: #FFF4E3;
                border: 1px solid #F4D3A0;
            }

            QFrame#statCard[cardType='count'] {
                background: #E8F4FF;
                border: 1px solid #B8D9F5;
            }

            QFrame#statCard[cardType='stock'] {
                background: #EAF9EE;
                border: 1px solid #BEE7CA;
            }

            QFrame#statCard[cardType='cost'] {
                background: #FFF0F0;
                border: 1px solid #F5C2C2;
            }

            QFrame#statCard[cardType='profit'] {
                background: #F2F3FF;
                border: 1px solid #CFD2FA;
            }

            QFrame#statCard[cardType='expenses'] {
                background: #FFEFF3;
                border: 1px solid #F7C6D1;
            }

            QLabel#statValue {
                color: #0E2A47;
                font-size: 24px;
                font-weight: 800;
            }

            QLabel#statDesc {
                color: #5C6B7A;
                font-size: 12px;
                font-weight: 600;
            }

            QPushButton {
                background: #0F5B8D;
                color: #FFFFFF;
                border: 1px solid #0B4A73;
                border-radius: 10px;
                font-weight: 600;
                padding: 8px 12px;
            }

            QPushButton:hover { background: #0B4A73; }
            QPushButton:pressed { background: #093B5C; }

            QPushButton[quickAction='true'] {
                background: #FFFFFF;
                color: #0E2A47;
                border: 1px solid #C8D8E8;
                font-weight: 700;
            }

            QPushButton[quickAction='true']:hover {
                background: #EFF6FD;
                border: 1px solid #9FC2E3;
            }

            QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox, QDateEdit, QTextEdit {
                background: #FFFFFF;
                border: 1px solid #D7DDE4;
                border-radius: 10px;
                padding: 6px 8px;
                color: #1C2430;
            }

            QLineEdit:focus, QComboBox:focus, QSpinBox:focus, QDoubleSpinBox:focus, QDateEdit:focus, QTextEdit:focus {
                border: 1px solid #0F5B8D;
            }

            QTableWidget {
                background: #FFFFFF;
                border: 1px solid #D7DDE4;
                border-radius: 10px;
                gridline-color: #E8EDF2;
                selection-background-color: #FAE9C8;
                selection-color: #1C2430;
            }

            QTableWidget::item {
                padding: 6px;
            }

            QHeaderView::section {
                background: #EDF2F7;
                color: #1C2430;
                border: 1px solid #D7DDE4;
                padding: 7px;
                font-weight: 700;
            }

            QMessageBox QLabel {
                color: #1C2430;
            }
        """)



    def set_content(self, widget: QWidget, title: str = None):

        # Reemplaza el contenido del area de contenido

        layout = self.content_area.layout()

        # eliminar widgets actuales

        while layout.count():

            item = layout.takeAt(0)

            w = item.widget()

            if w:

                w.setParent(None)

        if title is None:
            if widget is self.home_widget:
                title = "Inicio"
            else:
                title = (widget.windowTitle() or "").strip()

        module_colors = {
            "Inicio": ("#E2E8F0", "#CBD5E1", "#0F172A"),
            "Productos": ("#DBEAFE", "#93C5FD", "#1E3A8A"),
            "Clientes": ("#E0E7FF", "#A5B4FC", "#312E81"),
            "Compras": ("#FEF3C7", "#FCD34D", "#78350F"),
            "Activos Fijos": ("#EDE9FE", "#C4B5FD", "#4C1D95"),
            "Gastos": ("#FEE2E2", "#FCA5A5", "#7F1D1D"),
            "Nueva Venta": ("#DCFCE7", "#86EFAC", "#14532D"),
            "Historial de Ventas": ("#CCFBF1", "#5EEAD4", "#134E4A"),
        }
        bg, border, fg = module_colors.get(title, ("#E2E8F0", "#CBD5E1", "#0F172A"))

        self.page_title_label.setText(title)
        self.page_title_label.setStyleSheet(
            f"background:{bg}; border:1px solid {border}; color:{fg}; "
            "font-size:18px; font-weight:700; border-radius:10px; padding:10px 14px;"
        )
        self.page_title_label.setVisible(bool(title) and title != "Inicio")
        self._set_nav_active(title)

        layout.addWidget(self.page_title_label)
        layout.addWidget(widget)

        # Si volvemos al home, actualizar estadísticas

        if widget is self.home_widget:

            try:

                self.actualizar_home_stats()

            except Exception:

                pass

    def _set_nav_active(self, title: str):
        try:
            navs = getattr(self, "nav_buttons", {})
            for key, btn in navs.items():
                btn.setProperty("active", key == title)
                btn.style().unpolish(btn)
                btn.style().polish(btn)
                btn.update()
        except Exception:
            pass



    def generar_titulo_colores(self):

        """Genera HTML con el título 'Tienda GuPa' en colores alternados."""

        texto = "Tienda GuPa"

        color1 = "#1976d2"  # Azul

        color2 = "#FF6B6B"  # Rojo/coral

        html = '<span style="font-size:64px; font-weight:900; letter-spacing:2px; text-shadow: 2px 2px 4px rgba(0,0,0,0.2);">'

        for i, letra in enumerate(texto):

            color = color1 if i % 2 == 0 else color2

            html += f'<span style="color:{color};">{letra}</span>'

        html += '</span>'

        return html





    def abrir_ver_productos(self):

        panel = VentanaVerProductos(self)
        self.set_content(panel, "Productos")

    

    def abrir_ver_clientes(self):

        panel = PanelClientes(self)

        self.set_content(panel, "Clientes")



    def abrir_compras(self):

        panel = PanelCompras(self)

        self.set_content(panel, "Compras")



    def abrir_gastos(self):

        panel = PanelGastos(self)

        self.set_content(panel, "Gastos")

    def abrir_activos_fijos(self):

        panel = PanelActivosFijos(self)

        self.set_content(panel, "Activos Fijos")

    

    def abrir_nueva_venta(self):

        panel = VentanaNuevaVenta(self)
        try:
            panel.cargar_clientes_combo()
        except Exception:
            pass
        self.set_content(panel, "Nueva Venta")
        try:
            self.actualizar_home_stats()
        except Exception:
            pass



    def abrir_historial_ventas(self):

        panel = PanelHistorialVentas(self)

        self.set_content(panel, "Historial de Ventas")



    def abrir_ajustes(self):

        dlg = DialogAjustes(self)

        dlg.exec_()



    def abrir_importar_excel(self):

        ruta, _ = QFileDialog.getOpenFileName(self, "Seleccionar archivo Excel", "", "Archivos Excel (*.xlsx *.xls)")

        if not ruta:

            return



        try:

            resumen = importar_desde_excel(ruta)

            mensajes = [

                f" Insertados: {resumen.get('inserted', 0)}",

                f" Actualizados: {resumen.get('updated', 0)}",

                f" Omitidos: {resumen.get('skipped', 0)}",

                f"Total filas: {resumen.get('total_filas', 0)}"

            ]

            

            if resumen.get('errors'):

                mensajes.append(f"\n Errores ({len(resumen.get('errors'))}):")

                for error in resumen.get('errors')[:5]:  # Mostrar primeros 5 errores

                    mensajes.append(f"   {error}")

                if len(resumen.get('errors')) > 5:

                    mensajes.append(f"  ... y {len(resumen.get('errors')) - 5} más")

            

            QMessageBox.information(self, "Importación completa", "\n".join(mensajes))

        except Exception as e:

            QMessageBox.critical(self, "Error al importar", f"Verifica que:\n El archivo esté en formato Excel\n Las columnas sean: codigo, nombre, descripcion, precio_compra, precio_venta, stock\n\nError: {str(e)}")



    def abrir_importar_generar(self):

        ruta, _ = QFileDialog.getOpenFileName(self, "Seleccionar archivo Excel para mapear productos", "", "Archivos Excel (*.xlsx *.xls)")

        if not ruta:

            return



        prefijo, ok = QInputDialog.getText(self, "Prefijo de código", "Prefijo para códigos automáticos:", text="PRD")

        if not ok:

            return



        try:

            resumen = importar_desde_excel_generar_codigos(ruta, prefix=prefijo or 'PRD')

            mensajes = [

                f" Insertados: {resumen.get('inserted', 0)}",

                f"Total filas: {resumen.get('total_filas', 0)}"

            ]

            if resumen.get('errors'):

                mensajes.append(f"\n Errores ({len(resumen.get('errors'))}):")

                for error in resumen.get('errors')[:5]:

                    mensajes.append(f"   {error}")

                if len(resumen.get('errors')) > 5:

                    mensajes.append(f"  ... y {len(resumen.get('errors')) - 5} más")



            QMessageBox.information(self, "Importación (mapear) completa", "\n".join(mensajes))

        except Exception as e:

            QMessageBox.critical(self, "Error al importar (mapear)", str(e))



    def abrir_exportar_excel(self):

        ruta, _ = QFileDialog.getSaveFileName(self, 'Guardar productos como', '', 'Archivos Excel (*.xlsx)')

        if not ruta:

            return



        try:

            try:

                import pandas as pd

            except Exception:

                QMessageBox.warning(self, 'Falta dependencia', 'Para exportar a Excel instale pandas y openpyxl:\n\npython -m pip install pandas openpyxl')

                return



            conn = db_connect()

            cur = conn.cursor()

            cur.execute('''

                SELECT id_producto, codigo, nombre, descripcion,

                       precio_compra, precio_venta, stock, fecha_agregado

                FROM productos

                ORDER BY nombre

            ''')

            filas = cur.fetchall()

            columnas = [d[0] for d in cur.description]

            conn.close()



            df = pd.DataFrame(filas, columns=columnas)

            df.to_excel(ruta, index=False, engine='openpyxl')



            QMessageBox.information(self, 'Exportar', f'Productos exportados correctamente a:\n{ruta}')



        except Exception as e:

            QMessageBox.critical(self, 'Error al exportar', f'No se pudo exportar los productos:\n{e}')



    def actualizar_home_stats(self):

        try:

            with db_connect() as conn:

                cur = conn.cursor()



                # 1. Total de ventas (excluye anuladas si existe columna estado)
                try:
                    cur.execute("PRAGMA table_info('ventas')")
                    vcols = {r[1] for r in cur.fetchall()}
                except Exception:
                    vcols = set()
                where_estado = " WHERE COALESCE(estado, 'COMPLETADA') <> 'ANULADA'" if "estado" in vcols else ""
                try:
                    cur.execute("PRAGMA table_info('detalle_venta')")
                    dvcols = {r[1] for r in cur.fetchall()}
                except Exception:
                    dvcols = set()
                if "costo_unitario_venta" in dvcols:
                    costo_expr = "COALESCE(NULLIF(dv.costo_unitario_venta, 0), p.costo_unitario, p.precio_compra, 0)"
                else:
                    costo_expr = "COALESCE(p.costo_unitario, p.precio_compra, 0)"

                try:

                    total = fetch_scalar(cur, f"SELECT SUM(total_venta) FROM ventas{where_estado}", default=0.0)

                except Exception:

                    total = 0.0

                if total == 0.0:

                    # Si falla o no hay datos, usar esquema antiguo

                    total = fetch_scalar(cur, f"SELECT SUM(total) FROM ventas{where_estado}", default=0.0)



                # 2. Numero de ventas

                num_ventas = int(fetch_scalar(cur, f"SELECT COUNT(*) FROM ventas{where_estado}", default=0))



                # 3. Numero de productos

                num_productos = int(fetch_scalar(cur, 'SELECT COUNT(*) FROM productos', default=0))



                # 4. COSTO TOTAL - calcular usando costo_unitario_venta si existe

                try:

                    estado_sql = " WHERE COALESCE(v.estado, 'COMPLETADA') <> 'ANULADA'" if "estado" in vcols else ""
                    cur.execute(f'''
                        SELECT 
                            SUM(dv.cantidad * {costo_expr}) as costo_total
                        FROM detalle_venta dv
                        LEFT JOIN productos p ON dv.id_producto = p.id_producto
                        LEFT JOIN ventas v ON dv.id_venta = v.id_venta
                        {estado_sql}
                    ''')

                    row = cur.fetchone()

                    costo_total = (row[0] or 0.0) if row else 0.0

                except Exception as e:

                    print(f"Error calculando costo total: {e}")

                    costo_total = 0.0



                # 5. GANANCIA TOTAL - calcular directamente: (precio_venta - costo) * cantidad

                try:

                    estado_sql = " WHERE COALESCE(v.estado, 'COMPLETADA') <> 'ANULADA'" if "estado" in vcols else ""
                    cur.execute(f'''
                        SELECT 
                            SUM((dv.precio_unitario - {costo_expr}) * dv.cantidad) as ganancia
                        FROM detalle_venta dv
                        LEFT JOIN productos p ON dv.id_producto = p.id_producto
                        LEFT JOIN ventas v ON dv.id_venta = v.id_venta
                        {estado_sql}
                    ''')

                    row = cur.fetchone()

                    ganancia_total = (row[0] or 0.0) if row else 0.0

                except Exception as e:

                    print(f"Error calculando ganancia total: {e}")

                    # Si falla el calculo detallado, usar diferencia entre total y costo

                    ganancia_total = total - costo_total

                try:
                    gastos_total = fetch_scalar(cur, "SELECT SUM(monto) FROM gastos", default=0.0)
                except Exception:
                    gastos_total = 0.0
                ganancia_neta = ganancia_total - gastos_total



            # Formatear y asignar
            set_money_label(self.lbl_total_ventas_valor, total)
            
            self.lbl_num_ventas_valor.setText(str(num_ventas))
            self.lbl_num_productos_valor.setText(str(num_productos))
            
            set_money_label(self.lbl_costo_total_valor, costo_total)
            
            set_money_label(self.lbl_ganancia_total_valor, ganancia_total)
            if hasattr(self, "lbl_ganancia_neta_valor"):
                set_money_label(self.lbl_ganancia_neta_valor, ganancia_neta)
            if hasattr(self, "lbl_gastos_total_valor"):
                set_money_label(self.lbl_gastos_total_valor, gastos_total)
                

        except Exception as e:

            # no bloquear la UI si falla la consulta

            print('Error actualizando estadísticas:', e)









class VentanaNuevaVenta(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)
        self.parent_window = parent

        self.setWindowTitle("Nueva Venta")

        self.setGeometry(100, 100, 900, 550)

        self.productos_seleccionados = []

        self.configurar_interfaz()

        self.cargar_productos_disponibles()



    def configurar_interfaz(self):

        layout_principal = QVBoxLayout()

        # ===============================
        # SECCIÓN: CLIENTE
        # ===============================
        layout_cliente = QHBoxLayout()
        layout_cliente.addWidget(QLabel("Cliente:"))
        self.cmb_cliente = QComboBox()
        layout_cliente.addWidget(self.cmb_cliente, 1)
        layout_principal.addLayout(layout_cliente)

        self.cargar_clientes_combo()



        # ===============================

        # SECCIÓN: PRODUCTOS DISPONIBLES

        # ===============================

        layout_seleccion = QHBoxLayout()



        self.tabla_productos = QTableWidget()

        self.tabla_productos.setColumnCount(4)

        self.tabla_productos.setHorizontalHeaderLabels([

            "Código", "Nombre", "Precio Venta", "Stock"

        ])

        self.tabla_productos.setSelectionBehavior(QTableWidget.SelectRows)

        self.tabla_productos.setEditTriggers(QTableWidget.NoEditTriggers)

        self.tabla_productos.horizontalHeader().setStretchLastSection(True)



        self.txt_buscar_producto = QLineEdit()
        self.txt_buscar_producto.setPlaceholderText("Buscar por codigo o nombre...")
        self.txt_buscar_producto.textChanged.connect(self.filtrar_productos_disponibles)
        self.txt_buscar_producto.returnPressed.connect(self.seleccionar_primer_producto_filtrado)

        layout_productos = QVBoxLayout()
        layout_productos.addWidget(QLabel("Buscar Producto:"))
        layout_productos.addWidget(self.txt_buscar_producto)
        layout_productos.addWidget(self.tabla_productos)

        layout_seleccion.addLayout(layout_productos)



        layout_cantidad = QVBoxLayout()

        self.spin_cantidad = QSpinBox()

        self.spin_cantidad.setMinimum(1)



        btn_agregar = QPushButton("Agregar a Venta")

        btn_agregar.clicked.connect(self.agregar_producto_a_venta)



        layout_cantidad.addWidget(QLabel("Cantidad:"))

        layout_cantidad.addWidget(self.spin_cantidad)

        layout_cantidad.addStretch()

        layout_cantidad.addWidget(btn_agregar)



        layout_seleccion.addLayout(layout_cantidad)



        # ===============================

        # SECCIÓN: PRODUCTOS EN LA VENTA

        # ===============================

        self.tabla_venta = QTableWidget()

        self.tabla_venta.setColumnCount(4)

        self.tabla_venta.setHorizontalHeaderLabels([

            "Producto", "Cantidad", "Precio Unitario", "Subtotal"

        ])

        self.tabla_venta.setEditTriggers(QTableWidget.NoEditTriggers)

        self.tabla_venta.horizontalHeader().setStretchLastSection(True)



        # Botón para eliminar producto de la venta

        self.btn_eliminar = QPushButton("Eliminar Producto Seleccionado")

        self.btn_eliminar.clicked.connect(self.eliminar_producto_de_venta)

        self.btn_editar = QPushButton("Editar Producto Seleccionado")
        self.btn_editar.clicked.connect(self.editar_producto_de_venta)



        # ===============================

        # TOTAL

        # ===============================

        layout_total = QHBoxLayout()

        self.lbl_total = QLabel("TOTAL:")

        self.lbl_valor_total = QLabel("0.00 Bs.")

        self.lbl_valor_total.setStyleSheet(

            "font-size: 16px; font-weight: bold; color: green;"

        )



        layout_total.addStretch()

        layout_total.addWidget(self.lbl_total)

        layout_total.addWidget(self.lbl_valor_total)



        # ===============================

        # BOTONES

        # ===============================

        layout_botones = QHBoxLayout()

        btn_confirmar = QPushButton("Confirmar Venta")

        btn_confirmar.clicked.connect(self.confirmar_venta)



        btn_cancelar = QPushButton("Cancelar")

        btn_cancelar.clicked.connect(self.close)



        layout_botones.addStretch()

        layout_botones.addWidget(btn_confirmar)

        layout_botones.addWidget(btn_cancelar)



        # ===============================

        # ARMAR LAYOUT1

        # ===============================

        layout_principal.addLayout(layout_seleccion)

        layout_principal.addWidget(QLabel("Productos en la venta:"))

        layout_principal.addWidget(self.tabla_venta)

        layout_acciones_venta = QHBoxLayout()
        layout_acciones_venta.addWidget(self.btn_editar)
        layout_acciones_venta.addWidget(self.btn_eliminar)
        layout_acciones_venta.addStretch()
        layout_principal.addLayout(layout_acciones_venta)

        layout_principal.addLayout(layout_total)

        layout_principal.addLayout(layout_botones)



        self.setLayout(layout_principal)

    def showEvent(self, event):
        super().showEvent(event)
        try:
            self.cargar_clientes_combo()
        except Exception:
            pass

    def cargar_clientes_combo(self):
        self.cmb_cliente.clear()
        self.cmb_cliente.addItem("S/N", None)
        try:
            conn = db_connect()
            cur = conn.cursor()
            cur.execute("SELECT id_cliente, nombre_razon_social FROM clientes ORDER BY nombre_razon_social")
            rows = cur.fetchall()
            conn.close()
        except Exception:
            rows = []
        for cid, nombre in rows:
            self.cmb_cliente.addItem(nombre, cid)



    # ==================================================

    def cargar_productos_disponibles(self):

        self.tabla_productos.setRowCount(0)



        conn = db_connect()

        cursor = conn.cursor()

        cursor.execute("""

            SELECT codigo, nombre, precio_venta, stock

            FROM productos

            WHERE stock > 0

            ORDER BY nombre

        """)

        productos = cursor.fetchall()

        conn.close()



        for fila, prod in enumerate(productos):

            self.tabla_productos.insertRow(fila)

            for col, val in enumerate(prod):

                self.tabla_productos.setItem(

                    fila, col, QTableWidgetItem(str(val))

                )
        try:
            self.filtrar_productos_disponibles(self.txt_buscar_producto.text())
        except Exception:
            pass



    # ==================================================

    def filtrar_productos_disponibles(self, texto):
        filtro = (texto or "").strip().lower()
        for fila in range(self.tabla_productos.rowCount()):
            item_codigo = self.tabla_productos.item(fila, 0)
            item_nombre = self.tabla_productos.item(fila, 1)
            codigo = (item_codigo.text() if item_codigo else "").lower()
            nombre = (item_nombre.text() if item_nombre else "").lower()
            visible = (not filtro) or (filtro in codigo) or (filtro in nombre)
            self.tabla_productos.setRowHidden(fila, not visible)

    def seleccionar_primer_producto_filtrado(self):
        for fila in range(self.tabla_productos.rowCount()):
            if not self.tabla_productos.isRowHidden(fila):
                self.tabla_productos.setCurrentCell(fila, 0)
                item = self.tabla_productos.item(fila, 0)
                if item is not None:
                    self.tabla_productos.scrollToItem(item)
                return

    def agregar_producto_a_venta(self):

        fila = self.tabla_productos.currentRow()

        if fila == -1:

            QMessageBox.warning(self, "Atención", "Selecciona un producto.")

            return



        codigo = self.tabla_productos.item(fila, 0).text()

        nombre = self.tabla_productos.item(fila, 1).text()

        precio = float(self.tabla_productos.item(fila, 2).text())

        stock = int(self.tabla_productos.item(fila, 3).text())

        cantidad = self.spin_cantidad.value()



        if cantidad > stock:

            QMessageBox.warning(

                self, "Stock insuficiente",

                f"Solo hay {stock} unidades disponibles."

            )

            return



        # Evitar duplicados

        for p in self.productos_seleccionados:

            if p["codigo"] == codigo:

                QMessageBox.warning(

                    self, "Duplicado",

                    "Este producto ya fue agregado."

                )

                return



        subtotal = cantidad * precio



        self.productos_seleccionados.append({

            "codigo": codigo,

            "nombre": nombre,

            "precio": precio,

            "cantidad": cantidad

        })



        fila_venta = self.tabla_venta.rowCount()

        self.tabla_venta.insertRow(fila_venta)

        self.tabla_venta.setItem(fila_venta, 0, QTableWidgetItem(nombre))

        self.tabla_venta.setItem(fila_venta, 1, QTableWidgetItem(str(cantidad)))

        self.tabla_venta.setItem(fila_venta, 2, QTableWidgetItem(f"{precio:.2f}"))

        self.tabla_venta.setItem(fila_venta, 3, QTableWidgetItem(f"{subtotal:.2f}"))



        self.actualizar_total()



    # ==================================================

    def actualizar_total(self):

        total = sum(p["cantidad"] * p["precio"] for p in self.productos_seleccionados)

        self.lbl_valor_total.setText(f"{total:.2f} Bs.")

    def limpiar_venta_actual(self):
        self.productos_seleccionados = []
        self.tabla_venta.setRowCount(0)
        try:
            self.spin_cantidad.setValue(1)
        except Exception:
            pass
        try:
            if hasattr(self, "cmb_cliente") and self.cmb_cliente.count() > 0:
                self.cmb_cliente.setCurrentIndex(0)
        except Exception:
            pass
        self.actualizar_total()
        self.cargar_productos_disponibles()



    # ==================================================

    def eliminar_producto_de_venta(self):

        fila_seleccionada = self.tabla_venta.currentRow()

        if fila_seleccionada == -1:

            QMessageBox.warning(self, "Atención", "Selecciona un producto para eliminar.")

            return

        

        # Eliminar de la lista por indice para mantener consistencia con la tabla
        if 0 <= fila_seleccionada < len(self.productos_seleccionados):
            self.productos_seleccionados.pop(fila_seleccionada)

        

        # Eliminar fila de la tabla

        self.tabla_venta.removeRow(fila_seleccionada)

        

        # Actualizar total

        self.actualizar_total()



    # ==================================================

    def editar_producto_de_venta(self):

        fila_seleccionada = self.tabla_venta.currentRow()

        if fila_seleccionada == -1:

            QMessageBox.warning(self, "AtenciÃ³n", "Selecciona un producto para editar.")

            return

        if fila_seleccionada >= len(self.productos_seleccionados):

            QMessageBox.warning(self, "AtenciÃ³n", "No se pudo identificar el producto seleccionado.")

            return

        producto = self.productos_seleccionados[fila_seleccionada]

        stock_db = 0.0

        try:

            conn = db_connect()

            cur = conn.cursor()

            cur.execute("SELECT stock FROM productos WHERE codigo = ?", (producto["codigo"],))

            row = cur.fetchone()

            stock_db = float(row[0] or 0.0) if row else 0.0

            conn.close()

        except Exception:

            stock_db = 0.0

        max_cantidad = int(max(1.0, stock_db + float(producto["cantidad"])))

        dlg = QDialog(self)

        dlg.setWindowTitle("Editar Producto en Venta")

        form = QFormLayout(dlg)

        lbl_nombre = QLabel(producto["nombre"])

        spn_cantidad = QSpinBox()

        spn_cantidad.setMinimum(1)

        spn_cantidad.setMaximum(max_cantidad)

        spn_cantidad.setValue(int(producto["cantidad"]))

        spn_precio = QDoubleSpinBox()

        spn_precio.setDecimals(2)

        spn_precio.setRange(0.01, 999999.99)

        spn_precio.setValue(float(producto["precio"]))

        form.addRow("Producto:", lbl_nombre)

        form.addRow("Cantidad:", spn_cantidad)

        form.addRow("Precio Unitario:", spn_precio)

        botones = QHBoxLayout()

        btn_guardar = QPushButton("Guardar")

        btn_cancelar = QPushButton("Cancelar")

        btn_guardar.clicked.connect(dlg.accept)

        btn_cancelar.clicked.connect(dlg.reject)

        botones.addStretch()

        botones.addWidget(btn_guardar)

        botones.addWidget(btn_cancelar)

        form.addRow(botones)

        if dlg.exec_() != QDialog.Accepted:

            return

        nueva_cantidad = int(spn_cantidad.value())

        nuevo_precio = float(spn_precio.value())

        producto["cantidad"] = nueva_cantidad

        producto["precio"] = nuevo_precio

        subtotal = nueva_cantidad * nuevo_precio

        self.tabla_venta.setItem(fila_seleccionada, 1, QTableWidgetItem(str(nueva_cantidad)))

        self.tabla_venta.setItem(fila_seleccionada, 2, QTableWidgetItem(f"{nuevo_precio:.2f}"))

        self.tabla_venta.setItem(fila_seleccionada, 3, QTableWidgetItem(f"{subtotal:.2f}"))

        self.actualizar_total()

    # ==================================================

    def confirmar_venta_legacy(self):

        if not self.productos_seleccionados:

            QMessageBox.warning(self, "Atención", "No hay productos en la venta.")

            return



        if QMessageBox.question(

            self, "Confirmar Venta",

            f"¿Confirmar venta por {self.lbl_valor_total.text()}?",

            QMessageBox.Yes | QMessageBox.No

        ) != QMessageBox.Yes:

            return



        try:

            conn = db_connect()

            cursor = conn.cursor()



            total = sum(p["cantidad"] * p["precio"] for p in self.productos_seleccionados)
            id_cliente = self.cmb_cliente.currentData() if hasattr(self, "cmb_cliente") else None

            try:
                cursor.execute("PRAGMA table_info('ventas')")
                vcols = {r[1] for r in cursor.fetchall()}
            except Exception:
                vcols = set()

            if 'fecha' in vcols and 'total_venta' in vcols and 'id_cliente' in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, id_cliente, total_venta) VALUES (datetime('now','localtime'), ?, ?)",
                    (id_cliente, total)
                )
            elif 'fecha' in vcols and 'total_venta' in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, total_venta) VALUES (datetime('now','localtime'), ?)",
                    (total,)
                )
            elif 'fecha_venta' in vcols and 'total' in vcols and 'id_cliente' in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha_venta, id_cliente, total) VALUES (datetime('now','localtime'), ?, ?)",
                    (id_cliente, total)
                )
            elif 'fecha_venta' in vcols and 'total' in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha_venta, total) VALUES (datetime('now','localtime'), ?)",
                    (total,)
                )
            elif 'fecha' in vcols and 'total' in vcols and 'id_cliente' in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, id_cliente, total) VALUES (datetime('now','localtime'), ?, ?)",
                    (id_cliente, total)
                )
            elif 'fecha' in vcols and 'total' in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, total) VALUES (datetime('now','localtime'), ?)",
                    (total,)
                )
            elif 'total' in vcols:
                if 'id_cliente' in vcols:
                    cursor.execute("INSERT INTO ventas (id_cliente, total) VALUES (?, ?)", (id_cliente, total))
                else:
                    cursor.execute("INSERT INTO ventas (total) VALUES (?)", (total,))
            else:
                raise Exception("Esquema de ventas no reconocido")

            id_venta = cursor.lastrowid



            for p in self.productos_seleccionados:

                cursor.execute("""

                    INSERT INTO detalle_venta (id_venta, id_producto, cantidad, precio_unitario)

                    VALUES (?, (SELECT id_producto FROM productos WHERE codigo = ?), ?, ?)

                """, (id_venta, p["codigo"], p["cantidad"], p["precio"]))



                cursor.execute("""

                    UPDATE productos

                    SET stock = stock - ?

                    WHERE codigo = ?

                """, (p["cantidad"], p["codigo"]))



            conn.commit()

            conn.close()



            QMessageBox.information(self, "Éxito", "Venta registrada correctamente.")
            self.limpiar_venta_actual()



        except Exception as e:

            QMessageBox.critical(

                self, "Error",

                f"No se pudo registrar la venta:\n{e}"

            )



    



    # Override seguro del metodo para proteger consistencia de stock y totales.
    def confirmar_venta(self):
        if not self.productos_seleccionados:
            QMessageBox.warning(self, "Atención", "No hay productos en la venta.")
            return

        if QMessageBox.question(
            self,
            "Confirmar Venta",
            f"Confirmar venta por {self.lbl_valor_total.text()}?",
            QMessageBox.Yes | QMessageBox.No,
        ) != QMessageBox.Yes:
            return

        conn = None
        try:
            conn = db_connect()
            cursor = conn.cursor()

            total = sum(p["cantidad"] * p["precio"] for p in self.productos_seleccionados)
            id_cliente = self.cmb_cliente.currentData() if hasattr(self, "cmb_cliente") else None

            try:
                cursor.execute("PRAGMA table_info('ventas')")
                vcols = {r[1] for r in cursor.fetchall()}
            except Exception:
                vcols = set()
            try:
                cursor.execute("PRAGMA table_info('detalle_venta')")
                dvcols = {r[1] for r in cursor.fetchall()}
            except Exception:
                dvcols = set()

            if "fecha" in vcols and "total_venta" in vcols and "id_cliente" in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, id_cliente, total_venta) VALUES (datetime('now','localtime'), ?, ?)",
                    (id_cliente, total),
                )
            elif "fecha" in vcols and "total_venta" in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, total_venta) VALUES (datetime('now','localtime'), ?)",
                    (total,),
                )
            elif "fecha_venta" in vcols and "total" in vcols and "id_cliente" in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha_venta, id_cliente, total) VALUES (datetime('now','localtime'), ?, ?)",
                    (id_cliente, total),
                )
            elif "fecha_venta" in vcols and "total" in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha_venta, total) VALUES (datetime('now','localtime'), ?)",
                    (total,),
                )
            elif "fecha" in vcols and "total" in vcols and "id_cliente" in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, id_cliente, total) VALUES (datetime('now','localtime'), ?, ?)",
                    (id_cliente, total),
                )
            elif "fecha" in vcols and "total" in vcols:
                cursor.execute(
                    "INSERT INTO ventas (fecha, total) VALUES (datetime('now','localtime'), ?)",
                    (total,),
                )
            elif "total" in vcols:
                if "id_cliente" in vcols:
                    cursor.execute("INSERT INTO ventas (id_cliente, total) VALUES (?, ?)", (id_cliente, total))
                else:
                    cursor.execute("INSERT INTO ventas (total) VALUES (?)", (total,))
            else:
                raise Exception("Esquema de ventas no reconocido")

            id_venta = cursor.lastrowid

            for p in self.productos_seleccionados:
                codigo = p["codigo"]
                cantidad = float(p["cantidad"])
                precio = float(p["precio"])

                cursor.execute("SELECT id_producto FROM productos WHERE codigo = ?", (codigo,))
                row_prod = cursor.fetchone()
                if not row_prod:
                    raise Exception(f"Producto no encontrado: {codigo}")
                id_producto = int(row_prod[0])

                cursor.execute(
                    """
                    UPDATE productos
                    SET stock = stock - ?
                    WHERE id_producto = ? AND stock >= ?
                    """,
                    (cantidad, id_producto, cantidad),
                )
                if cursor.rowcount == 0:
                    raise Exception(f"Stock insuficiente para el producto: {codigo}")

                cursor.execute(
                    (
                        """
                        INSERT INTO detalle_venta (id_venta, id_producto, cantidad, precio_unitario, costo_unitario_venta)
                        VALUES (?, ?, ?, ?, ?)
                        """
                        if "costo_unitario_venta" in dvcols
                        else """
                        INSERT INTO detalle_venta (id_venta, id_producto, cantidad, precio_unitario)
                        VALUES (?, ?, ?, ?)
                        """
                    ),
                    (id_venta, id_producto, cantidad, precio, get_product_cost(cursor, id_producto))
                    if "costo_unitario_venta" in dvcols
                    else (id_venta, id_producto, cantidad, precio),
                )

            recompute_venta_totals(cursor, id_venta)
            conn.commit()

            QMessageBox.information(self, "Éxito", "Venta registrada correctamente.")
            self.limpiar_venta_actual()

        except Exception as e:
            if conn is not None:
                try:
                    conn.rollback()
                except Exception:
                    pass
            QMessageBox.critical(self, "Error", f"No se pudo registrar la venta:\n{e}")
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

class VentanaHistorialVentas(QWidget):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.setWindowTitle("Historial de Ventas")

        self.setGeometry(150, 150, 800, 500)

        self.configurar_tabla()



    def configurar_tabla(self):

        layout = QVBoxLayout()

        filtro_layout = QHBoxLayout()

        filtro_layout.addWidget(QLabel("Filtro:"))

        self.cmb_rango = QComboBox()

        self.cmb_rango.addItems([

            "Todos",

            "Hoy",

            "Fecha",

            "Semana",

            "Mes",

        ])

        self.date_ref = QDateEdit()

        self.date_ref.setCalendarPopup(True)

        self.date_ref.setDate(QDate.currentDate())

        self.btn_buscar = QPushButton("Buscar")

        self.btn_buscar.clicked.connect(self.aplicar_filtro)

        self.cmb_rango.currentIndexChanged.connect(self.aplicar_filtro)

        self.date_ref.dateChanged.connect(self.aplicar_filtro)

        filtro_layout.addWidget(self.cmb_rango)

        filtro_layout.addWidget(self.date_ref)

        filtro_layout.addWidget(QLabel("Cliente:"))
        self.txt_cliente = QLineEdit()
        self.txt_cliente.setPlaceholderText("Nombre o NIT")
        self.txt_cliente.textChanged.connect(self.aplicar_filtro)
        filtro_layout.addWidget(self.txt_cliente)

        filtro_layout.addWidget(self.btn_buscar)

        filtro_layout.addStretch()

        self.lbl_ganancia = QLabel("Ganancia: 0.00")

        filtro_layout.addWidget(self.lbl_ganancia)

        layout.addLayout(filtro_layout)



        self.tabla_ventas = QTableWidget()

        self.tabla_ventas.setColumnCount(3)

        self.tabla_ventas.setHorizontalHeaderLabels(["ID Venta", "Fecha", "Total (Bs.)"])

        self.tabla_ventas.horizontalHeader().setStretchLastSection(True)



        self.btn_ver_detalles = QPushButton("Ver Detalles de la Venta Seleccionada")

        self.btn_ver_detalles.clicked.connect(self.mostrar_detalles_venta)

        self.btn_recibo = QPushButton("Generar Recibo PDF")

        self.btn_recibo.clicked.connect(self.generar_recibo_pdf)
        self.btn_eliminar_venta = QPushButton("Eliminar Venta Seleccionada")
        self.btn_eliminar_venta.clicked.connect(self.eliminar_venta_seleccionada)

        layout.addWidget(self.tabla_ventas)

        layout.addWidget(self.btn_ver_detalles)

        layout.addWidget(self.btn_recibo)
        layout.addWidget(self.btn_eliminar_venta)



        self.setLayout(layout)

        self.aplicar_filtro()

    def _build_date_filter(self, fecha_col):

        if not fecha_col:

            return "", []

        modo = self.cmb_rango.currentText() if hasattr(self, "cmb_rango") else "Todos"

        if modo == "Todos":

            return "", []

        if modo == "Hoy":

            hoy = datetime.now().date().isoformat()

            return f" WHERE date({fecha_col}) = ?", [hoy]

        ref_str = self.date_ref.date().toString("yyyy-MM-dd") if hasattr(self, "date_ref") else None

        if not ref_str:

            return "", []

        ref_date = datetime.strptime(ref_str, "%Y-%m-%d").date()

        if modo == "Fecha":

            return f" WHERE date({fecha_col}) = ?", [ref_str]

        if modo == "Semana":

            start = ref_date - timedelta(days=ref_date.weekday())

            end = start + timedelta(days=6)

            return f" WHERE date({fecha_col}) BETWEEN ? AND ?", [start.isoformat(), end.isoformat()]

        if modo == "Mes":

            start = ref_date.replace(day=1)

            if start.month == 12:

                next_month = start.replace(year=start.year + 1, month=1, day=1)

            else:

                next_month = start.replace(month=start.month + 1, day=1)

            end = next_month - timedelta(days=1)

            return f" WHERE date({fecha_col}) BETWEEN ? AND ?", [start.isoformat(), end.isoformat()]

        return "", []

    def aplicar_filtro(self):

        modo = self.cmb_rango.currentText() if hasattr(self, "cmb_rango") else "Todos"

        if hasattr(self, "date_ref"):

            self.date_ref.setEnabled(modo in ("Fecha", "Semana", "Mes"))

        self.cargar_ventas()

    def _build_cliente_filter(self, vcols, alias="v"):
        txt = ""
        if hasattr(self, "txt_cliente"):
            txt = (self.txt_cliente.text() or "").strip().lower()
        if not txt:
            return "", "", []
        if "id_cliente" not in vcols:
            return "", "1=0", []
        join_sql = f" LEFT JOIN clientes c ON {alias}.id_cliente = c.id_cliente"
        cond_sql = "(LOWER(COALESCE(c.nombre_razon_social, '')) LIKE ? OR LOWER(COALESCE(c.nit_ci_cex, '')) LIKE ?)"
        like = f"%{txt}%"
        return join_sql, cond_sql, [like, like]

    def cargar_ventas(self):

        self.tabla_ventas.setRowCount(0)



        conn = db_connect()

        cursor = conn.cursor()

        # Detectar columnas disponibles

        try:

            cursor.execute("PRAGMA table_info('ventas')")

            vcols = {r[1] for r in cursor.fetchall()}

        except Exception:

            vcols = set()



        fecha_col = "fecha" if "fecha" in vcols else ("fecha_venta" if "fecha_venta" in vcols else None)

        total_col = "total_venta" if "total_venta" in vcols else ("total" if "total" in vcols else None)



        ventas = []

        if fecha_col and total_col:

            where_sql, params = self._build_date_filter(fecha_col)
            base_where = ""
            if where_sql:
                base_where = where_sql.replace(" WHERE ", "", 1)
            join_cliente, cond_cliente, params_cliente = self._build_cliente_filter(vcols, alias="v")
            conds = []
            if base_where:
                conds.append(base_where)
            if cond_cliente:
                conds.append(cond_cliente)
            where_final = f" WHERE {' AND '.join(conds)}" if conds else ""
            sql = (
                f"SELECT v.id_venta, v.{fecha_col}, v.{total_col} "
                f"FROM ventas v{join_cliente}{where_final} ORDER BY v.{fecha_col} DESC"
            )
            params = list(params or []) + list(params_cliente or [])

            try:

                cursor.execute(sql, params)

                ventas = cursor.fetchall()

            except Exception:

                ventas = []

        conn.close()



        for fila, venta in enumerate(ventas):

            self.tabla_ventas.insertRow(fila)

            self.tabla_ventas.setItem(fila, 0, QTableWidgetItem(str(venta[0])))

            # venta[1] puede ser fecha o fecha_venta

            self.tabla_ventas.setItem(fila, 1, QTableWidgetItem(str(venta[1] or '')))

            try:

                val_total = float(venta[2])

            except Exception:

                val_total = 0.0

            self.tabla_ventas.setItem(fila, 2, QTableWidgetItem(f"{val_total:.2f}"))



        self._actualizar_ganancia(fecha_col, vcols)

    def _actualizar_ganancia(self, fecha_col, vcols):

        ganancia = 0.0

        conn = db_connect()

        cursor = conn.cursor()



        try:

            where_sql, params = self._build_date_filter(fecha_col)

            where_sql_v = where_sql.replace(f"date({fecha_col})", f"date(v.{fecha_col})") if where_sql else ""
            if where_sql_v:
                where_sql_v = where_sql_v.replace(" WHERE ", "", 1)
            join_cliente, cond_cliente, params_cliente = self._build_cliente_filter(vcols, alias="v")
            estado_sql = ""
            if "estado" in vcols:
                estado_sql = "COALESCE(v.estado, 'COMPLETADA') <> 'ANULADA'"

            try:
                cursor.execute("PRAGMA table_info('detalle_venta')")
                dvcols = {r[1] for r in cursor.fetchall()}
            except Exception:
                dvcols = set()
            if "costo_unitario_venta" in dvcols:
                costo_expr = "COALESCE(NULLIF(dv.costo_unitario_venta, 0), p.costo_unitario, p.precio_compra, 0)"
            else:
                costo_expr = "COALESCE(p.costo_unitario, p.precio_compra, 0)"

            sql = f"""

                SELECT SUM((dv.precio_unitario - {costo_expr}) * dv.cantidad)

                FROM detalle_venta dv

                LEFT JOIN productos p ON dv.id_producto = p.id_producto

                LEFT JOIN ventas v ON dv.id_venta = v.id_venta
                {join_cliente}
                {" WHERE " + " AND ".join([c for c in (where_sql_v, estado_sql, cond_cliente) if c]) if any((where_sql_v, estado_sql, cond_cliente)) else ""}

            """

            params = list(params or []) + list(params_cliente or [])
            cursor.execute(sql, params)

            row = cursor.fetchone()

            ganancia = float(row[0] or 0.0)

        except Exception:

            ganancia = 0.0

        finally:

            conn.close()



        if hasattr(self, "lbl_ganancia"):

            self.lbl_ganancia.setText(f"Ganancia: {ganancia:.2f}")

    def eliminar_venta_seleccionada(self):
        fila = self.tabla_ventas.currentRow()
        if fila == -1:
            QMessageBox.warning(self, "Aviso", "Selecciona una venta primero.")
            return

        id_venta = int(self.tabla_ventas.item(fila, 0).text())
        if (
            QMessageBox.question(
                self,
                "Eliminar Venta",
                "Se eliminara la venta seleccionada. Esta accion no se puede deshacer.\nContinuar?",
                QMessageBox.Yes | QMessageBox.No,
            )
            != QMessageBox.Yes
        ):
            return

        conn = None
        try:
            conn = db_connect()
            cur = conn.cursor()

            # Devolver stock antes de borrar detalle (si existe detalle)
            cur.execute("SELECT id_producto, cantidad FROM detalle_venta WHERE id_venta = ?", (id_venta,))
            detalles = cur.fetchall()
            for pid, cant in detalles:
                try:
                    cur.execute("UPDATE productos SET stock = stock + ? WHERE id_producto = ?", (cant, pid))
                except Exception:
                    pass

            # Limpiar dependencias y eliminar cabecera
            cur.execute("DELETE FROM detalle_venta WHERE id_venta = ?", (id_venta,))
            try:
                cur.execute("DELETE FROM venta_edits WHERE id_venta = ?", (id_venta,))
            except Exception:
                pass
            cur.execute("DELETE FROM ventas WHERE id_venta = ?", (id_venta,))

            conn.commit()

            try:
                self.cargar_ventas()
            except Exception:
                pass
            try:
                if hasattr(self, "parent_window") and self.parent_window:
                    self.parent_window.actualizar_home_stats()
            except Exception:
                pass

            QMessageBox.information(self, "Éxito", "Venta eliminada correctamente.")
        except Exception as e:
            if conn is not None:
                try:
                    conn.rollback()
                except Exception:
                    pass
            QMessageBox.critical(self, "Error", f"No se pudo eliminar la venta:\n{e}")
        finally:
            if conn is not None:
                try:
                    conn.close()
                except Exception:
                    pass

    def mostrar_detalles_venta(self):

        fila_seleccionada = self.tabla_ventas.currentRow()

        if fila_seleccionada == -1:

            QMessageBox.warning(self, "Advertencia", "Selecciona una venta primero!")

            return



        id_venta = int(self.tabla_ventas.item(fila_seleccionada, 0).text())



        conn = db_connect()

        cursor = conn.cursor()
        try:
            cursor.execute("PRAGMA table_info('detalle_venta')")
            dvcols = {r[1] for r in cursor.fetchall()}
        except Exception:
            dvcols = set()
        if "costo_unitario_venta" in dvcols:
            costo_expr = "COALESCE(NULLIF(dv.costo_unitario_venta, 0), p.costo_unitario, p.precio_compra, 0)"
        else:
            costo_expr = "COALESCE(p.costo_unitario, p.precio_compra, 0)"

        cursor.execute(f'''

            SELECT dv.id_detalle, dv.id_producto, p.codigo, p.nombre, dv.cantidad, dv.precio_unitario, dv.cantidad * dv.precio_unitario, {costo_expr}

            FROM detalle_venta dv

            LEFT JOIN productos p ON dv.id_producto = p.id_producto

            WHERE dv.id_venta = ?

        ''', (id_venta,))

        detalles = cursor.fetchall()

        conn.close()



        ventana = QDialog(self)

        ventana.setWindowTitle(f"Detalles de Venta #{id_venta}")

        ventana.setGeometry(200, 200, 800, 500)

        layout = QVBoxLayout()



        tabla = QTableWidget()

        tabla.setColumnCount(6)

        tabla.setHorizontalHeaderLabels(["ID", "Código", "Producto", "Cantidad", "Precio Unitario", "Subtotal"])

        tabla.horizontalHeader().setStretchLastSection(True)



        original_qty = {}

        idprod_map = {}
        costo_map = {}



        for i, row in enumerate(detalles):

            id_detalle, id_producto, codigo, nombre, cantidad, precio_unitario, subtotal, costo_unit = row

            tabla.insertRow(i)

            tabla.setItem(i, 0, QTableWidgetItem(str(id_detalle)))

            tabla.setItem(i, 1, QTableWidgetItem(str(codigo)))

            tabla.setItem(i, 2, QTableWidgetItem(str(nombre)))



            item_cant = QTableWidgetItem(str(cantidad))

            item_cant.setFlags(item_cant.flags() | Qt.ItemIsEditable)

            tabla.setItem(i, 3, item_cant)



            item_prec = QTableWidgetItem(f"{precio_unitario:.2f}" if precio_unitario is not None else "0.00")

            item_prec.setFlags(item_prec.flags() | Qt.ItemIsEditable)

            tabla.setItem(i, 4, item_prec)



            tabla.setItem(i, 5, QTableWidgetItem(f"{subtotal:.2f}" if subtotal is not None else "0.00"))



            original_qty[id_detalle] = float(cantidad)

            idprod_map[id_detalle] = int(id_producto) if id_producto is not None else None
            try:
                costo_map[id_detalle] = float(costo_unit or 0.0)
            except Exception:
                costo_map[id_detalle] = 0.0



        layout.addWidget(tabla)



        # Resumen dinámico (total, costo, ganancia)

        resumen_layout = QHBoxLayout()

        lbl_total = QLabel("Total: 0.00")

        lbl_costo = QLabel("Costo: 0.00")

        lbl_ganancia = QLabel("Ganancia: 0.00")

        lbl_total.setStyleSheet('font-weight:700; color:green')

        lbl_costo.setStyleSheet('color:#333')

        lbl_ganancia.setStyleSheet('color:#555')

        resumen_layout.addWidget(lbl_total)

        resumen_layout.addWidget(lbl_costo)

        resumen_layout.addWidget(lbl_ganancia)

        resumen_layout.addStretch()

        layout.addLayout(resumen_layout)



        btns = QHBoxLayout()

        btn_guardar = QPushButton("Guardar Cambios")

        btn_eliminar = QPushButton("Eliminar Línea")

        btn_agregar = QPushButton("Agregar Línea")

        btn_historial = QPushButton("Historial Ediciones")
        btn_anular = QPushButton("Anular Venta")
        btn_cerrar = QPushButton("Cerrar")



        btns.addWidget(btn_guardar)

        btns.addWidget(btn_eliminar)

        btns.addWidget(btn_agregar)

        btns.addWidget(btn_historial)
        btns.addWidget(btn_anular)
        btns.addStretch()
        btns.addWidget(btn_cerrar)



        layout.addLayout(btns)

        ventana.setLayout(layout)



        def show_historial():

            try:

                connh = db_connect()

                curh = connh.cursor()

                curh.execute("SELECT id_edit, usuario, fecha, accion FROM venta_edits WHERE id_venta = ? ORDER BY fecha DESC", (id_venta,))

                rows = curh.fetchall()

                connh.close()

            except Exception:

                rows = []



            dlg = QDialog(ventana)

            dlg.setWindowTitle(f"Historial de ediciones - Venta #{id_venta}")

            dlg.setGeometry(250, 250, 600, 300)

            lay = QVBoxLayout()

            tbl = QTableWidget()

            tbl.setColumnCount(4)

            tbl.setHorizontalHeaderLabels(["ID", "Usuario", "Fecha", "Acción"])

            tbl.horizontalHeader().setStretchLastSection(True)

            for i, r in enumerate(rows):

                tbl.insertRow(i)

                tbl.setItem(i, 0, QTableWidgetItem(str(r[0])))

                tbl.setItem(i, 1, QTableWidgetItem(str(r[1] or '')))

                tbl.setItem(i, 2, QTableWidgetItem(str(r[2] or '')))

                tbl.setItem(i, 3, QTableWidgetItem(str(r[3] or '')))

            lay.addWidget(tbl)

            bclose = QPushButton('Cerrar')

            bclose.clicked.connect(dlg.accept)

            lay.addWidget(bclose)

            dlg.setLayout(lay)

            dlg.exec_()



        def actualizar_subtotales_en_tabla():

            total_local = 0.0

            costo_local = 0.0
            conn_cost = None
            cur_cost = None

            for r in range(tabla.rowCount()):

                try:

                    cant = float(tabla.item(r, 3).text())

                except Exception:

                    cant = 0.0

                try:

                    prec = float(tabla.item(r, 4).text())

                except Exception:

                    prec = 0.0

                subtotal = cant * prec

                tabla.setItem(r, 5, QTableWidgetItem(f"{subtotal:.2f}"))

                total_local += subtotal

                # calcular costo usando costo_unitario_venta si existe

                try:

                    id_det = int(tabla.item(r, 0).text())

                except Exception:

                    id_det = None

                id_prod = idprod_map.get(id_det)

                costo_unit = costo_map.get(id_det, 0.0)
                if (costo_unit is None or costo_unit <= 0) and id_prod is not None:
                    try:
                        if conn_cost is None:
                            conn_cost = db_connect()
                            cur_cost = conn_cost.cursor()
                        costo_unit = get_product_cost(cur_cost, id_prod)
                        costo_map[id_det] = costo_unit
                    except Exception:
                        costo_unit = 0.0

                costo_local += float(costo_unit or 0.0) * cant



            # calcular ganancia por diferencia unitaria

            gan_local = 0.0

            for r in range(tabla.rowCount()):

                try:

                    cant = float(tabla.item(r, 3).text())

                except Exception:

                    cant = 0.0

                try:

                    prec = float(tabla.item(r, 4).text())

                except Exception:

                    prec = 0.0

                id_det = None

                try:

                    id_det = int(tabla.item(r, 0).text())

                except Exception:

                    id_det = None

                id_prod = idprod_map.get(id_det)

                costo_unit = costo_map.get(id_det, 0.0)
                if (costo_unit is None or costo_unit <= 0) and id_prod is not None:
                    try:
                        if conn_cost is None:
                            conn_cost = db_connect()
                            cur_cost = conn_cost.cursor()
                        costo_unit = get_product_cost(cur_cost, id_prod)
                        costo_map[id_det] = costo_unit
                    except Exception:
                        costo_unit = 0.0

                gan_local += (prec - float(costo_unit or 0.0)) * cant



            lbl_total.setText(f"Total: {total_local:.2f}")

            lbl_costo.setText(f"Costo: {costo_local:.2f}")

            lbl_ganancia.setText(f"Ganancia: {gan_local:.2f}")

            if conn_cost is not None:
                try:
                    conn_cost.close()
                except Exception:
                    pass



        def guardar_cambios():

            # aplicar cambios a detalle_venta y ajustar stock y totales

            try:

                conn = db_connect()

                cur = conn.cursor()
                try:
                    cur.execute("PRAGMA table_info('detalle_venta')")
                    dvcols = {r[1] for r in cur.fetchall()}
                except Exception:
                    dvcols = set()
                has_costo_col = "costo_unitario_venta" in dvcols



                # Validar que al aumentar cantidades no se quede stock negativo

                insuficientes = []
                invalidos = []

                for r in range(tabla.rowCount()):

                    id_det = int(tabla.item(r, 0).text())

                    id_prod = idprod_map.get(id_det)

                    old_c = original_qty.get(id_det, 0.0)

                    try:

                        new_cant = float(tabla.item(r, 3).text())

                    except Exception:

                        new_cant = 0.0

                    if new_cant <= 0:
                        invalidos.append((id_prod, "cantidad"))
                        continue
                    if abs(new_cant - round(new_cant)) > 1e-6:
                        invalidos.append((id_prod, "cantidad_entera"))
                        continue
                    if id_prod is not None and new_cant > old_c:

                        need = new_cant - old_c

                        cur.execute("SELECT stock FROM productos WHERE id_producto = ?", (id_prod,))

                        row = cur.fetchone()

                        current_stock = row[0] if row else 0

                        if current_stock < need:

                            insuficientes.append((id_prod, need, current_stock))



                if invalidos:
                    msg = "Hay lineas con cantidad invalida (debe ser mayor a 0 y entera)."
                    QMessageBox.critical(self, "Error", msg)
                    conn.close()
                    return

                if insuficientes:

                    msg = "Stock insuficiente para los siguientes productos:\n"

                    for pid, need, have in insuficientes:

                        msg += f" - id_producto={pid}: necesita {need}, disponible {have}\n"

                    QMessageBox.critical(self, "Error", msg)

                    conn.close()

                    return



                # recopilar nuevos valores y aplicar diffs de stock

                total = 0.0

                for r in range(tabla.rowCount()):

                    id_det = int(tabla.item(r, 0).text())

                    id_prod = idprod_map.get(id_det)

                    try:

                        new_cant = float(tabla.item(r, 3).text())

                    except Exception:

                        new_cant = 0.0

                    try:

                        new_prec = float(tabla.item(r, 4).text())

                    except Exception:

                        new_prec = 0.0

                    if new_cant <= 0:
                        raise ValueError("Cantidad invalida: debe ser mayor a 0")
                    if abs(new_cant - round(new_cant)) > 1e-6:
                        raise ValueError("Cantidad invalida: debe ser entera")
                    if new_prec < 0:
                        raise ValueError("Precio invalido: no puede ser negativo")

                    new_sub = new_cant * new_prec



                    # actualizar detalle

                    cur.execute('''

                        UPDATE detalle_venta SET cantidad = ?, precio_unitario = ? WHERE id_detalle = ?

                    ''', (new_cant, new_prec, id_det))



                    # actualizar stock: devolver si se disminuyó cantidad, restar si aumentó

                    old_c = original_qty.get(id_det, 0.0)

                    delta = old_c - new_cant

                    if id_prod is not None and delta != 0:

                        cur.execute("UPDATE productos SET stock = stock + ? WHERE id_producto = ?", (delta, id_prod))

                    if has_costo_col:
                        costo_unit = costo_map.get(id_det, 0.0)
                        if costo_unit is None or costo_unit <= 0:
                            costo_unit = get_product_cost(cur, id_prod) if id_prod is not None else 0.0
                            costo_map[id_det] = costo_unit
                        try:
                            cur.execute(
                                "UPDATE detalle_venta SET costo_unitario_venta = ? WHERE id_detalle = ?",
                                (float(costo_unit or 0.0), id_det),
                            )
                        except Exception:
                            pass


                    total += new_sub



                # recalcular costo_total y ganancia usando costo_unitario

                costo_total = 0.0

                ganancia = 0.0

                for r in range(tabla.rowCount()):

                    id_det = int(tabla.item(r, 0).text())

                    id_prod = idprod_map.get(id_det)

                    try:

                        cant = float(tabla.item(r, 3).text())

                    except Exception:

                        cant = 0.0

                    try:

                        prec = float(tabla.item(r, 4).text())

                    except Exception:

                        prec = 0.0

                    if id_prod is not None:
                        costo_unit = costo_map.get(id_det, 0.0)
                        if costo_unit is None or costo_unit <= 0:
                            costo_unit = get_product_cost(cur, id_prod)
                            costo_map[id_det] = costo_unit
                        costo_total += float(costo_unit or 0.0) * cant
                        ganancia += (prec - float(costo_unit or 0.0)) * cant



                recompute_venta_totals(cur, id_venta)



                # registrar edición con usuario/fecha (usar usuario por defecto si existe)

                try:

                    default_user = get_default_usuario()

                    if default_user:

                        usuario = default_user

                        ok_usuario = True

                    else:

                        usuario, ok_usuario = QInputDialog.getText(self, 'Registrar edición', 'Usuario responsable (opcional):')

                    if ok_usuario and usuario.strip():

                        cur.execute('INSERT INTO venta_edits (id_venta, usuario, fecha, accion) VALUES (?, ?, datetime(\'now\',\'-4 hours\'), ?)', (id_venta, usuario.strip(), 'editar_detalle'))

                except Exception:

                    pass



                conn.commit()

                conn.close()

                QMessageBox.information(self, "Éxito", "Cambios guardados")

                ventana.close()

                self.cargar_ventas()

                # actualizar estadísticas del home si existe

                try:

                    if hasattr(self, 'parent_window') and self.parent_window:

                        self.parent_window.actualizar_home_stats()

                except Exception:

                    pass

            except Exception as e:

                QMessageBox.critical(self, "Error", f"No se pudo guardar los cambios:\n{e}")



        def eliminar_linea():

            r = tabla.currentRow()

            if r == -1:

                QMessageBox.warning(self, "Atención", "Selecciona una línea para eliminar")

                return

            if QMessageBox.question(self, "Confirmar", "¿Eliminar la línea seleccionada?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:

                return

            id_det = int(tabla.item(r, 0).text())

            id_prod = idprod_map.get(id_det)

            old_c = original_qty.get(id_det, 0.0)

            try:

                conn = db_connect()

                cur = conn.cursor()

                # eliminar y devolver stock

                if id_prod is not None:

                    cur.execute("UPDATE productos SET stock = stock + ? WHERE id_producto = ?", (old_c, id_prod))

                cur.execute("DELETE FROM detalle_venta WHERE id_detalle = ?", (id_det,))
                recompute_venta_totals(cur, id_venta)

                # registrar edición (usar usuario por defecto si existe)

                try:

                    default_user = get_default_usuario()

                    if default_user:

                        usuario = default_user

                        ok_usuario = True

                    else:

                        usuario, ok_usuario = QInputDialog.getText(self, 'Registrar edición', 'Usuario responsable (opcional):')

                    if ok_usuario and usuario.strip():

                        cur.execute('INSERT INTO venta_edits (id_venta, usuario, fecha, accion) VALUES (?, ?, datetime(\'now\',\'-4 hours\'), ?)', (id_venta, usuario.strip(), f'eliminar_linea:{id_det}'))

                except Exception:

                    pass

                conn.commit()

                conn.close()

                tabla.removeRow(r)

                QMessageBox.information(self, "Éxito", "Línea eliminada")

                actualizar_subtotales_en_tabla()

                self.cargar_ventas()

                try:

                    if hasattr(self, 'parent_window') and self.parent_window:

                        self.parent_window.actualizar_home_stats()

                except Exception:

                    pass

            except Exception as e:

                QMessageBox.critical(self, "Error", f"No se pudo eliminar la línea:\n{e}")



        def agregar_linea():

            # Dialogo con combo de productos

            dlg = QDialog(self)

            dlg.setWindowTitle('Agregar Línea')

            f = QFormLayout()

            combo = QComboBox()

            # cargar productos con codigo, nombre y stock

            try:

                conn = db_connect()

                cur = conn.cursor()

                cur.execute("SELECT id_producto, codigo, nombre, stock, precio_venta FROM productos ORDER BY nombre")

                prods = cur.fetchall()

                conn.close()

            except Exception:

                prods = []



            for p in prods:

                pid, cod, nombre, stock, precio_v = p

                combo.addItem(f"{cod} - {nombre} (stock:{stock})", (pid, cod, precio_v))



            spin_cant = QSpinBox()
            spin_cant.setRange(1, 9999999)

            spin_prec = QDoubleSpinBox()

            spin_prec.setRange(0.0, 99999999.99)

            spin_prec.setDecimals(2)



            def on_combo_change(idx):

                if idx >= 0:

                    data = combo.itemData(idx)

                    if data and data[2] is not None:

                        try:

                            spin_prec.setValue(float(data[2]))

                        except Exception:

                            pass



            combo.currentIndexChanged.connect(on_combo_change)



            f.addRow('Producto:', combo)

            f.addRow('Cantidad:', spin_cant)

            f.addRow('Precio unitario:', spin_prec)



            btns2 = QHBoxLayout()

            b_ok = QPushButton('Agregar')

            b_cancel = QPushButton('Cancelar')

            btns2.addWidget(b_ok)

            btns2.addWidget(b_cancel)

            f.addRow(btns2)

            dlg.setLayout(f)



            def do_add():

                idx = combo.currentIndex()

                if idx < 0:

                    return

                pid, cod, precio_def = combo.itemData(idx)

                cantidad = int(spin_cant.value())

                precio = float(spin_prec.value())

                if cantidad <= 0:

                    QMessageBox.warning(self, 'Atención', 'Cantidad debe ser mayor a cero')

                    return

                # validar stock

                try:

                    conn = db_connect()

                    cur = conn.cursor()

                    cur.execute('SELECT stock FROM productos WHERE id_producto = ?', (pid,))

                    row = cur.fetchone()

                    conn.close()

                    current_stock = row[0] if row else 0

                    if current_stock < cantidad:

                        QMessageBox.critical(self, 'Error', f'Stock insuficiente: disponible {current_stock}, pedido {cantidad}')

                        return

                except Exception:

                    pass



                try:

                    conn = db_connect()

                    cur = conn.cursor()

                    cur.execute(
                        "UPDATE productos SET stock = stock - ? WHERE id_producto = ? AND stock >= ?",
                        (cantidad, pid, cantidad),
                    )
                    if cur.rowcount == 0:
                        raise Exception("No se pudo descontar stock; verifica inventario disponible.")

                    cur.execute("PRAGMA table_info('detalle_venta')")
                    dvcols = {r[1] for r in cur.fetchall()}
                    if "costo_unitario_venta" in dvcols:
                        cur.execute(
                            "INSERT INTO detalle_venta (id_venta, id_producto, cantidad, precio_unitario, costo_unitario_venta) VALUES (?, ?, ?, ?, ?)",
                            (id_venta, pid, cantidad, precio, get_product_cost(cur, pid)),
                        )
                    else:
                        cur.execute(
                            "INSERT INTO detalle_venta (id_venta, id_producto, cantidad, precio_unitario) VALUES (?, ?, ?, ?)",
                            (id_venta, pid, cantidad, precio),
                        )
                    recompute_venta_totals(cur, id_venta)

                    # registrar edición (usar usuario por defecto si existe)

                    try:

                        default_user = get_default_usuario()

                        if default_user:

                            usuario = default_user

                            ok_usuario = True

                        else:

                            usuario, ok_usuario = QInputDialog.getText(self, 'Registrar edición', 'Usuario responsable (opcional):')

                        if ok_usuario and usuario.strip():

                            cur.execute('INSERT INTO venta_edits (id_venta, usuario, fecha, accion) VALUES (?, ?, datetime(\'now\',\'-4 hours\'), ?)', (id_venta, usuario.strip(), f'agregar_linea:{pid}'))

                    except Exception:

                        pass

                    conn.commit()

                    conn.close()

                    dlg.accept()

                    ventana.close()

                    self.mostrar_detalles_venta()

                    try:

                        if hasattr(self, 'parent_window') and self.parent_window:

                            self.parent_window.actualizar_home_stats()

                    except Exception:

                        pass

                except Exception as e:

                    QMessageBox.critical(self, 'Error', f'No se pudo agregar la línea:\n{e}')



            b_ok.clicked.connect(do_add)

            b_cancel.clicked.connect(dlg.reject)

            dlg.exec_()



        btn_guardar.clicked.connect(guardar_cambios)

        btn_eliminar.clicked.connect(eliminar_linea)

        btn_agregar.clicked.connect(agregar_linea)

        btn_historial.clicked.connect(show_historial)
        btn_anular.clicked.connect(lambda: self.anular_venta(id_venta, ventana))
        btn_cerrar.clicked.connect(ventana.close)



        # ocultar columna ID para mejor UX

        tabla.setColumnHidden(0, True)



        # recalcular subtotales al cambiar celdas

        tabla.itemChanged.connect(lambda it: actualizar_subtotales_en_tabla())



        ventana.exec_()

    def generar_recibo_pdf(self):

        fila_seleccionada = self.tabla_ventas.currentRow()
        if fila_seleccionada == -1:
            QMessageBox.warning(self, "Advertencia", "Selecciona una venta primero!")
            return

        id_venta = int(self.tabla_ventas.item(fila_seleccionada, 0).text())

        try:
            conn = db_connect()
            cur = conn.cursor()

            try:
                cur.execute("PRAGMA table_info('ventas')")
                vcols = {r[1] for r in cur.fetchall()}
            except Exception:
                vcols = set()

            fecha_col = "fecha" if "fecha" in vcols else ("fecha_venta" if "fecha_venta" in vcols else None)
            total_col = "total_venta" if "total_venta" in vcols else ("total" if "total" in vcols else None)
            tiene_cliente = "id_cliente" in vcols

            sel_cols = []
            if fecha_col:
                sel_cols.append(fecha_col)
            if total_col:
                sel_cols.append(total_col)
            if tiene_cliente:
                sel_cols.append("id_cliente")

            if sel_cols:
                cur.execute(f"SELECT {', '.join(sel_cols)} FROM ventas WHERE id_venta = ?", (id_venta,))
                row = cur.fetchone()
            else:
                row = None

            fecha_db = None
            id_cliente = None
            if row:
                idx = 0
                if fecha_col:
                    fecha_db = row[idx]
                    idx += 1
                if total_col:
                    idx += 1
                if tiene_cliente:
                    id_cliente = row[idx] if idx < len(row) else None

            if id_cliente:
                cur.execute("SELECT nombre_razon_social FROM clientes WHERE id_cliente = ?", (id_cliente,))
                rcli = cur.fetchone()
                cliente_nombre = rcli[0] if rcli else "Cliente"
            else:
                cliente_nombre = "S/N"

            cur.execute("""
                SELECT p.codigo, p.nombre, dv.cantidad, dv.precio_unitario
                FROM detalle_venta dv
                LEFT JOIN productos p ON dv.id_producto = p.id_producto
                WHERE dv.id_venta = ?
            """, (id_venta,))
            detalles = cur.fetchall()

            conn.close()

            productos = []
            for r in detalles:
                codigo, nombre, cantidad, precio_unit = r
                productos.append({
                    "codigo": codigo,
                    "nombre": nombre,
                    "cantidad": float(cantidad or 0),
                    "precio": float(precio_unit or 0),
                })

            fecha_bolivia = datetime.now()
            if fecha_db:
                try:
                    fecha_bolivia = datetime.fromisoformat(str(fecha_db))
                except Exception:
                    pass

            base_dir = os.path.dirname(os.path.abspath(__file__))
            out_dir = os.path.join(base_dir, "ventas_pdf")
            os.makedirs(out_dir, exist_ok=True)
            sugerido = os.path.join(out_dir, f"venta_{id_venta}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf")
            ruta, _ = QFileDialog.getSaveFileName(self, "Guardar Recibo PDF", sugerido, "PDF (*.pdf)")
            if not ruta:
                return

            ok_pdf, res_pdf = generar_pdf_venta(
                {
                    "id_venta": id_venta,
                    "fecha": fecha_bolivia.strftime("%Y-%m-%d %H:%M:%S"),
                    "fecha_archivo": fecha_bolivia,
                    "cliente": cliente_nombre,
                },
                productos,
                out_path=ruta
            )

            if ok_pdf:
                QMessageBox.information(self, "PDF", f"Recibo generado:\n{res_pdf}")
            else:
                QMessageBox.warning(self, "PDF", str(res_pdf))

        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo generar el recibo:\n{e}")

    def anular_venta(self, id_venta, ventana=None):
        if QMessageBox.question(self, "Anular Venta", "¿Anular esta venta y devolver el stock?", QMessageBox.Yes | QMessageBox.No) != QMessageBox.Yes:
            return
        try:
            conn = db_connect()
            cur = conn.cursor()

            cur.execute("SELECT id_producto, cantidad FROM detalle_venta WHERE id_venta = ?", (id_venta,))
            rows = cur.fetchall()
            for pid, cant in rows:
                try:
                    cur.execute("UPDATE productos SET stock = stock + ? WHERE id_producto = ?", (cant, pid))
                except Exception:
                    pass

            cur.execute("DELETE FROM detalle_venta WHERE id_venta = ?", (id_venta,))

            try:
                cur.execute("PRAGMA table_info('ventas')")
                vcols = {r[1] for r in cur.fetchall()}
            except Exception:
                vcols = set()

            if 'estado' in vcols:
                cur.execute("UPDATE ventas SET estado = 'ANULADA' WHERE id_venta = ?", (id_venta,))
            if 'total_venta' in vcols:
                cur.execute("UPDATE ventas SET total_venta = 0 WHERE id_venta = ?", (id_venta,))
            elif 'total' in vcols:
                cur.execute("UPDATE ventas SET total = 0 WHERE id_venta = ?", (id_venta,))
            if 'costo_total' in vcols:
                cur.execute("UPDATE ventas SET costo_total = 0 WHERE id_venta = ?", (id_venta,))
            if 'ganancia' in vcols:
                cur.execute("UPDATE ventas SET ganancia = 0 WHERE id_venta = ?", (id_venta,))

            conn.commit()
            conn.close()

            if ventana is not None:
                ventana.close()
            try:
                self.cargar_ventas()
            except Exception:
                pass

            QMessageBox.information(self, "Venta Anulada", "La venta fue anulada y el stock fue devuelto.")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"No se pudo anular la venta:\n{e}")





class PanelHistorialVentas(VentanaHistorialVentas):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.parent_window = parent



class DialogAjustes(QDialog):

    def __init__(self, parent=None):

        super().__init__(parent)

        self.setWindowTitle('Ajustes')

        self.configurar()



    def configurar(self):

        layout = QFormLayout()

        self.txt_usuario = QLineEdit()

        self.txt_usuario.setPlaceholderText('Usuario por defecto (opcional)')

        self.txt_usuario.setText(get_default_usuario())



        btns = QHBoxLayout()

        b_save = QPushButton('Guardar')

        b_cancel = QPushButton('Cancelar')

        btns.addWidget(b_save)

        btns.addWidget(b_cancel)



        layout.addRow('Usuario por defecto:', self.txt_usuario)

        layout.addRow(btns)

        self.setLayout(layout)



        b_save.clicked.connect(self.guardar)

        b_cancel.clicked.connect(self.reject)



    def guardar(self):

        u = str(self.txt_usuario.text() or '').strip()

        set_default_usuario(u)

        QMessageBox.information(self, 'Ajustes', 'Usuario por defecto guardado')

        self.accept()



    def volver_home(self):

        if self.parent_window and hasattr(self.parent_window, 'home_widget'):

            self.parent_window.set_content(self.parent_window.home_widget)





# ===============================

# MAIN

# ===============================

if __name__ == "__main__":

    crear_base_datos()
    asegurar_tabla_detalle_venta()



    app = QApplication(sys.argv)

    ventana = VentanaPrincipal()

    ventana.show()

    sys.exit(app.exec())


