import sys
import os
import re
import sqlite3
import hashlib
import unicodedata

from cliente_api import (
    borrar_dashboard_servidor,
    cargar_lote,
    descargar_control_dispersion,
    desactivar_lote_servidor,
    generar_excel_servidor,
    generar_layout_servidor,
    importar_historico_dashboard_servidor,
    obtener_anios_dashboard,
    obtener_datos_dashboard,
    obtener_errores,
    obtener_resumen,
    registrar_errores_servidor,
)
from copy import copy
from datetime import datetime, date

from openpyxl import load_workbook, Workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment

from PySide6.QtWidgets import (
    QApplication,
    QWidget,
    QVBoxLayout,
    QHBoxLayout,
    QLabel,
    QPushButton,
    QFileDialog,
    QMessageBox,
    QLineEdit,
    QSpinBox,
    QGroupBox,
    QRadioButton,
    QButtonGroup,
    QComboBox,
    QInputDialog,
    QDateEdit,
    QDialog,
    QGridLayout,
)

from PySide6.QtCore import Qt, QDate, QRectF

from PySide6.QtGui import QPainter, QColor, QPen, QFont


BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_NAME = os.path.join(BASE_DIR, "folios.db")


def conectar_bd():
    conexion = sqlite3.connect(DB_NAME)
    conexion.execute("PRAGMA foreign_keys = ON")
    return conexion


def crear_base_datos():
    conexion = conectar_bd()
    cursor = conexion.cursor()

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS archivos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            hash_archivo TEXT UNIQUE NOT NULL,
            hash_contenido TEXT,
            ruta_origen TEXT,
            nombre TEXT NOT NULL,
            hoja TEXT NOT NULL,
            columna_folio INTEGER NOT NULL,
            total_folios INTEGER NOT NULL,
            fecha_registro TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS entregas (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archivo_id INTEGER NOT NULL,
            entregado_a TEXT NOT NULL,
            tipo_entrega TEXT,
            cantidad INTEGER NOT NULL,
            archivo_generado TEXT NOT NULL,
            fecha TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (archivo_id) REFERENCES archivos(id)
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS folios_usados (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archivo_id INTEGER NOT NULL,
            fila_excel INTEGER NOT NULL,
            entrega_id INTEGER NOT NULL,

            UNIQUE(archivo_id, fila_excel),

            FOREIGN KEY (archivo_id) REFERENCES archivos(id),
            FOREIGN KEY (entrega_id) REFERENCES entregas(id)
        )
    """)

    cursor.execute("""
        CREATE TABLE IF NOT EXISTS entrega_archivos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            entrega_id INTEGER NOT NULL,
            archivo_id INTEGER NOT NULL,
            cantidad INTEGER NOT NULL,

            FOREIGN KEY (entrega_id) REFERENCES entregas(id),
            FOREIGN KEY (archivo_id) REFERENCES archivos(id)
        )
    """)

    # NUEVA TABLA:
    # Guarda cuáles Excel estaban cargados
    # cuando se cerró la aplicación.
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS archivos_activos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archivo_id INTEGER NOT NULL,
            ruta TEXT NOT NULL,
            orden INTEGER NOT NULL,

            UNIQUE(archivo_id),

            FOREIGN KEY (archivo_id) REFERENCES archivos(id)
        )
    """)

    # Folios reportados posteriormente como error.
    # Se conserva el registro del error, pero el folio se reintegra
    # al grupo de disponibles para que pueda volver a asignarse.
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS folios_error (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            archivo_id INTEGER NOT NULL,
            fila_excel INTEGER NOT NULL,
            entrega_id INTEGER,
            folio_valor TEXT NOT NULL,
            archivo_error TEXT,
            fecha_registro TEXT DEFAULT CURRENT_TIMESTAMP,

            UNIQUE(archivo_id, fila_excel),

            FOREIGN KEY (archivo_id) REFERENCES archivos(id),
            FOREIGN KEY (entrega_id) REFERENCES entregas(id)
        )
    """)

    # Excel historicos usados exclusivamente para las graficas.
    # No afectan los folios disponibles ni las asignaciones operativas.
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS dashboard_importados (
            folio_valor TEXT PRIMARY KEY,
            entregado_a TEXT NOT NULL,
            tipo_entrega TEXT NOT NULL,
            fecha TEXT NOT NULL,
            archivo_origen TEXT,
            hash_archivo TEXT,
            fecha_importacion TEXT DEFAULT CURRENT_TIMESTAMP
        )
    """)

    # Registros excluidos del Dashboard.
    # No elimina asignaciones ni libera folios.
    cursor.execute("""
        CREATE TABLE IF NOT EXISTS dashboard_excluidos (
            entrega_id INTEGER PRIMARY KEY,
            fecha_exclusion TEXT DEFAULT CURRENT_TIMESTAMP,
            FOREIGN KEY (entrega_id) REFERENCES entregas(id)
        )
    """)

    # Unificar tambien registros historicos de Cosio.
    nombre_cosio_anterior = "Cos\u00edo"

    cursor.execute("""
        UPDATE entregas
        SET entregado_a = 'Cosio'
        WHERE entregado_a = ?
           OR entregado_a IN (
                'COSIO',
                'cosio',
                'Cosio'
           )
    """, (
        nombre_cosio_anterior,
    ))

    # Compatibilidad con bases de datos anteriores.
    # Separamos el identificador interno del lote del hash real del contenido,
    # para permitir que dos archivos distintos se sumen aunque tengan
    # exactamente el mismo contenido.
    cursor.execute("PRAGMA table_info(archivos)")
    columnas_archivos = {
        fila[1]
        for fila in cursor.fetchall()
    }

    if "hash_contenido" not in columnas_archivos:
        cursor.execute(
            "ALTER TABLE archivos ADD COLUMN hash_contenido TEXT"
        )

    if "ruta_origen" not in columnas_archivos:
        cursor.execute(
            "ALTER TABLE archivos ADD COLUMN ruta_origen TEXT"
        )

    # Los registros antiguos usaban hash_archivo como hash del contenido.
    cursor.execute("""
        UPDATE archivos
        SET hash_contenido = hash_archivo
        WHERE hash_contenido IS NULL
           OR hash_contenido = ''
    """)

    # Recuperar la ruta de los archivos activos ya existentes.
    cursor.execute("""
        UPDATE archivos
        SET ruta_origen = (
            SELECT aa.ruta
            FROM archivos_activos aa
            WHERE aa.archivo_id = archivos.id
            LIMIT 1
        )
        WHERE (
            ruta_origen IS NULL
            OR ruta_origen = ''
        )
        AND EXISTS (
            SELECT 1
            FROM archivos_activos aa
            WHERE aa.archivo_id = archivos.id
        )
    """)

    # Si la base ya existía, agrega la columna sin borrar datos.
    cursor.execute("PRAGMA table_info(entregas)")
    columnas_entregas = {fila[1] for fila in cursor.fetchall()}

    if "tipo_entrega" not in columnas_entregas:
        cursor.execute(
            "ALTER TABLE entregas ADD COLUMN tipo_entrega TEXT"
        )

    conexion.commit()
    conexion.close()


def calcular_hash(ruta):
    sha256 = hashlib.sha256()

    with open(ruta, "rb") as archivo:
        while True:
            bloque = archivo.read(65536)

            if not bloque:
                break

            sha256.update(bloque)

    return sha256.hexdigest()


def limpiar_texto(texto):
    if texto is None:
        return ""

    return str(texto).strip().lower()


def normalizar_folio(valor):
    """Convierte un ID CONS a texto estable para poder compararlo."""
    if valor is None:
        return ""

    if isinstance(valor, float) and valor.is_integer():
        return str(int(valor))

    return str(valor).strip()


def normalizar_clave(texto):
    """Normaliza nombres para comparar municipios sin depender de acentos o mayúsculas."""
    if texto is None:
        return ""

    texto = str(texto).strip().lower()
    texto = unicodedata.normalize("NFKD", texto)
    texto = "".join(
        caracter
        for caracter in texto
        if not unicodedata.combining(caracter)
    )
    texto = re.sub(r"\s+", " ", texto)

    # En los Layout, "Villa Juarez (Asientos)" y "Villa Juarez"
    # se consideran el mismo destino; en pantalla se muestra con "(Asientos)".
    if re.fullmatch(r"villa juarez\s*\(asientos\)", texto):
        texto = "villa juarez"

    return texto


def analizar_excel(ruta):
    """
    Analiza el archivo maestro de folios.

    Este programa está preparado específicamente para el formato
    del Excel de trabajo, donde el identificador de cada folio está
    en la columna cuyo encabezado es "ID CONS".
    """
    libro = load_workbook(
        ruta,
        read_only=True,
        data_only=False
    )

    hoja = libro.active

    encabezados = [
        limpiar_texto(celda.value)
        for celda in hoja[1]
    ]

    columna_folio = None

    # El Excel de trabajo usa "ID CONS" como identificador de folio.
    for posicion, encabezado in enumerate(
        encabezados,
        start=1
    ):
        if encabezado == "id cons":
            columna_folio = posicion
            break

    if columna_folio is None:
        libro.close()
        raise ValueError(
            'El archivo no tiene la columna esperada "ID CONS".'
        )

    filas_validas = []

    for numero_fila, fila in enumerate(
        hoja.iter_rows(min_row=2),
        start=2
    ):
        valor = fila[columna_folio - 1].value

        if (
            valor is not None
            and str(valor).strip() != ""
        ):
            filas_validas.append(numero_fila)

    nombre_hoja = hoja.title

    libro.close()

    return (
        nombre_hoja,
        columna_folio,
        filas_validas,
        encabezados
    )


def nombre_seguro(texto):
    texto = texto.strip()

    texto = re.sub(
        r'[<>:"/\\|?*]',
        "",
        texto
    )

    texto = re.sub(
        r"\s+",
        "_",
        texto
    )

    return texto or "entrega"



class GraficaDashboard(QWidget):
    """Gráfica de Dashboard: pastel o barras horizontales."""

    COLORES = [
        QColor("#F4D9E6"),  # rosa pastel
        QColor("#DDD5EF"),  # lila pastel
        QColor("#CDECF6"),  # azul cielo pastel
        QColor("#DDEAC7"),  # verde pastel
        QColor("#F9E7C3"),  # vainilla pastel
        QColor("#F6D6CC"),  # durazno pastel
        QColor("#D9E4F5"),  # azul lavanda
        QColor("#E4DCCF"),  # beige pastel
        QColor("#CFE7DD"),  # menta suave
        QColor("#EAD6E7"),  # malva pastel
    ]

    def __init__(self, titulo, parent=None):
        super().__init__(parent)
        self.titulo = titulo
        self.datos = []
        self.tipo_grafica = "Pastel"
        self.setMinimumSize(500, 360)

    def establecer_tipo(self, tipo):
        self.tipo_grafica = tipo
        self.update()

    def establecer_datos(self, datos):
        self.datos = sorted(
            [
                (str(nombre), int(valor))
                for nombre, valor in datos
                if int(valor) > 0
            ],
            key=lambda item: item[1],
            reverse=True
        )
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)

        fuente_titulo = QFont()
        fuente_titulo.setPointSize(13)
        fuente_titulo.setBold(True)
        painter.setFont(fuente_titulo)
        painter.setPen(self.palette().text().color())
        painter.drawText(
            QRectF(10, 8, self.width() - 20, 32),
            Qt.AlignCenter,
            self.titulo
        )

        total = sum(valor for _, valor in self.datos)
        if total <= 0:
            painter.setFont(QFont("", 11))
            painter.drawText(
                QRectF(10, 70, self.width() - 20, 220),
                Qt.AlignCenter,
                "No hay asignaciones para los filtros seleccionados."
            )
            return

        if self.tipo_grafica == "Barras":
            self.dibujar_barras(painter, total)
        else:
            self.dibujar_pastel(painter, total)

    def dibujar_pastel(self, painter, total):
        tamano = min(235, max(160, self.height() - 105))
        rect_pastel = QRectF(20, 60, tamano, tamano)
        angulo_inicio = 90 * 16

        for indice, (nombre, valor) in enumerate(self.datos):
            angulo = int((valor / total) * 360 * 16)
            painter.setPen(QPen(self.palette().window().color(), 1))
            painter.setBrush(self.COLORES[indice % len(self.COLORES)])
            painter.drawPie(rect_pastel, angulo_inicio, -angulo)
            angulo_inicio -= angulo

        x_leyenda = rect_pastel.right() + 25
        y_leyenda = 66
        fuente_leyenda = QFont()
        fuente_leyenda.setPointSize(9)
        painter.setFont(fuente_leyenda)

        for indice, (nombre, valor) in enumerate(self.datos):
            porcentaje = valor / total * 100
            painter.fillRect(
                int(x_leyenda), int(y_leyenda), 14, 14,
                self.COLORES[indice % len(self.COLORES)]
            )
            painter.setPen(self.palette().text().color())
            painter.drawText(
                int(x_leyenda + 22),
                int(y_leyenda + 12),
                f"{nombre}: {valor:,} ({porcentaje:.1f}%)"
            )
            y_leyenda += 26

    def dibujar_barras(self, painter, total):
        margen_izquierdo = 190
        margen_derecho = 105
        y_inicial = 58
        cantidad = len(self.datos)
        alto_disponible = max(220, self.height() - y_inicial - 28)
        separacion = max(28, min(44, alto_disponible // max(cantidad, 1)))
        alto_barra = max(15, separacion - 10)
        ancho_maximo = max(
            100,
            self.width() - margen_izquierdo - margen_derecho
        )
        valor_maximo = max(valor for _, valor in self.datos)

        fuente = QFont()
        fuente.setPointSize(9)
        painter.setFont(fuente)

        for indice, (nombre, valor) in enumerate(self.datos):
            y = y_inicial + indice * separacion
            ancho = int(ancho_maximo * (valor / valor_maximo))

            painter.setPen(self.palette().text().color())
            painter.drawText(
                QRectF(8, y - 2, margen_izquierdo - 16, alto_barra + 8),
                Qt.AlignRight | Qt.AlignVCenter,
                nombre
            )

            painter.fillRect(
                int(margen_izquierdo), int(y), max(ancho, 2), int(alto_barra),
                self.COLORES[indice % len(self.COLORES)]
            )

            porcentaje = valor / total * 100
            painter.drawText(
                QRectF(
                    margen_izquierdo + ancho + 8,
                    y - 2,
                    margen_derecho - 8,
                    alto_barra + 8
                ),
                Qt.AlignLeft | Qt.AlignVCenter,
                f"{valor:,} ({porcentaje:.1f}%)"
            )


class DashboardFolios(QDialog):
    """
    Dashboard con dos fuentes de informacion:

    1) Entregas realizadas por esta aplicacion.
       Se reflejan automaticamente conforme se generan nuevos Excel.

    2) Excel historicos ya completos.
       Se pueden seleccionar varios archivos de una sola vez (por ejemplo,
       los 13 lotes de 2,000 folios) y se guardan solo para estadisticas.

    Los Excel historicos NO afectan el pool de folios disponibles.
    """

    MESES = [
        ("Todos", ""),
        ("Enero", "01"),
        ("Febrero", "02"),
        ("Marzo", "03"),
        ("Abril", "04"),
        ("Mayo", "05"),
        ("Junio", "06"),
        ("Julio", "07"),
        ("Agosto", "08"),
        ("Septiembre", "09"),
        ("Octubre", "10"),
        ("Noviembre", "11"),
        ("Diciembre", "12"),
    ]

    TIPOS = [
        ("Todos", ""),
        ("ISSEA", "ISSEA"),
        ("CBC", "CBC"),
        ("Layout", "Layout"),
    ]

    MESES_TEXTO = {
        "enero": 1,
        "ene": 1,
        "febrero": 2,
        "feb": 2,
        "marzo": 3,
        "mar": 3,
        "abril": 4,
        "abr": 4,
        "mayo": 5,
        "may": 5,
        "junio": 6,
        "jun": 6,
        "julio": 7,
        "jul": 7,
        "agosto": 8,
        "ago": 8,
        "septiembre": 9,
        "setiembre": 9,
        "sep": 9,
        "sept": 9,
        "octubre": 10,
        "oct": 10,
        "noviembre": 11,
        "nov": 11,
        "diciembre": 12,
        "dic": 12,
    }

    def __init__(self, gestor):
        super().__init__(gestor)

        self.gestor = gestor

        self.setWindowTitle(
            "Dashboard de Folios"
        )

        self.resize(
            1240,
            820
        )

        self.crear_interfaz()
        self.cargar_anios()
        self.actualizar_dashboard()

    # ------------------------------------------------
    # INTERFAZ
    # ------------------------------------------------
    def crear_interfaz(self):
        layout_principal = QVBoxLayout(
            self
        )

        titulo = QLabel(
            "DASHBOARD DE FOLIOS"
        )

        titulo.setAlignment(
            Qt.AlignCenter
        )

        titulo.setStyleSheet("""
            font-size: 22px;
            font-weight: bold;
            margin: 10px;
        """)

        layout_principal.addWidget(
            titulo
        )

        grupo_filtros = QGroupBox(
            "Filtros y datos"
        )

        layout_filtros = QVBoxLayout()

        # Primera fila: filtros.
        fila_filtros = QHBoxLayout()

        fila_filtros.addWidget(
            QLabel("Año:")
        )

        self.combo_anio = QComboBox()

        fila_filtros.addWidget(
            self.combo_anio
        )

        fila_filtros.addWidget(
            QLabel("Mes:")
        )

        self.combo_mes = QComboBox()

        for nombre, numero in self.MESES:
            self.combo_mes.addItem(
                nombre,
                numero
            )

        fila_filtros.addWidget(
            self.combo_mes
        )

        fila_filtros.addWidget(
            QLabel("Tipo:")
        )

        self.combo_tipo = QComboBox()

        for nombre, valor in self.TIPOS:
            self.combo_tipo.addItem(
                nombre,
                valor
            )

        fila_filtros.addWidget(
            self.combo_tipo
        )

        fila_filtros.addWidget(
            QLabel("Destino:")
        )

        self.combo_destino = QComboBox()

        self.combo_destino.addItem(
            "Todos",
            ""
        )

        for destino in self.gestor.nombres_fijos:
            self.combo_destino.addItem(
                destino,
                destino
            )

        fila_filtros.addWidget(
            self.combo_destino
        )

        fila_filtros.addWidget(
            QLabel("Grafica:")
        )

        self.combo_vista = QComboBox()

        self.combo_vista.addItems([
            "Pastel",
            "Barras"
        ])

        fila_filtros.addWidget(
            self.combo_vista
        )

        fila_filtros.addStretch()

        layout_filtros.addLayout(
            fila_filtros
        )

        # Segunda fila: acciones.
        fila_acciones = QHBoxLayout()

        self.boton_importar_historicos = QPushButton(
            "CARGAR EXCEL HISTORICOS PARA GRAFICAS"
        )

        self.boton_importar_historicos.setToolTip(
            (
                "Puedes seleccionar los 13 Excel de 2,000 folios "
                "al mismo tiempo. Solo se usan para el Dashboard."
            )
        )

        self.boton_importar_historicos.clicked.connect(
            self.importar_excels_historicos
        )

        fila_acciones.addWidget(
            self.boton_importar_historicos
        )

        self.boton_actualizar = QPushButton(
            "ACTUALIZAR"
        )

        self.boton_actualizar.clicked.connect(
            self.actualizar_dashboard
        )

        fila_acciones.addWidget(
            self.boton_actualizar
        )

        self.boton_borrar_dashboard = QPushButton(
            "BORRAR DATOS"
        )

        self.boton_borrar_dashboard.setToolTip(
            (
                "Limpia los historicos importados y oculta del Dashboard "
                "las entregas actuales, sin liberar folios."
            )
        )

        self.boton_borrar_dashboard.clicked.connect(
            self.borrar_datos_dashboard
        )

        fila_acciones.addWidget(
            self.boton_borrar_dashboard
        )

        fila_acciones.addStretch()

        layout_filtros.addLayout(
            fila_acciones
        )

        grupo_filtros.setLayout(
            layout_filtros
        )

        layout_principal.addWidget(
            grupo_filtros
        )

        # ------------------------------------------------
        # RESUMEN
        # ------------------------------------------------
        grupo_resumen = QGroupBox(
            "Resumen"
        )

        grid_resumen = QGridLayout()

        self.label_periodo = QLabel(
            "Asignados en el periodo: 0"
        )

        self.label_actuales = QLabel(
            "Asignados por la app: 0"
        )

        self.label_historicos = QLabel(
            "Historicos importados: 0"
        )

        self.label_cargados = QLabel(
            "Folios cargados actualmente: 0"
        )

        self.label_libres = QLabel(
            "Folios libres actualmente: 0"
        )

        self.label_filtro = QLabel(
            "Vista actual: Todos los registros"
        )

        for etiqueta in (
            self.label_periodo,
            self.label_actuales,
            self.label_historicos,
            self.label_cargados,
            self.label_libres,
            self.label_filtro
        ):
            etiqueta.setStyleSheet("""
                font-size: 14px;
                font-weight: bold;
                padding: 6px;
            """)

        grid_resumen.addWidget(
            self.label_periodo,
            0,
            0
        )

        grid_resumen.addWidget(
            self.label_actuales,
            0,
            1
        )

        grid_resumen.addWidget(
            self.label_historicos,
            1,
            0
        )

        grid_resumen.addWidget(
            self.label_cargados,
            1,
            1
        )

        grid_resumen.addWidget(
            self.label_libres,
            2,
            0
        )

        grid_resumen.addWidget(
            self.label_filtro,
            2,
            1
        )

        grupo_resumen.setLayout(
            grid_resumen
        )

        layout_principal.addWidget(
            grupo_resumen
        )

        # ------------------------------------------------
        # GRAFICAS
        # ------------------------------------------------
        fila_graficas = QHBoxLayout()

        self.grafica_destinos = GraficaDashboard(
            "Folios asignados por destino"
        )

        self.grafica_tipos = GraficaDashboard(
            "Separacion ISSEA / CBC / Layout"
        )

        fila_graficas.addWidget(
            self.grafica_destinos
        )

        fila_graficas.addWidget(
            self.grafica_tipos
        )

        layout_principal.addLayout(
            fila_graficas
        )

        self.boton_volver = QPushButton(
            "VOLVER AL MENU DE FOLIOS"
        )

        self.boton_volver.setMinimumHeight(
            42
        )

        self.boton_volver.setStyleSheet("""
            font-size: 14px;
            font-weight: bold;
            padding: 8px;
        """)

        self.boton_volver.clicked.connect(
            self.volver_menu_folios
        )

        layout_principal.addWidget(
            self.boton_volver
        )

        for combo in (
            self.combo_anio,
            self.combo_mes,
            self.combo_tipo,
            self.combo_destino,
            self.combo_vista
        ):
            combo.currentIndexChanged.connect(
                self.actualizar_dashboard
            )

    # ------------------------------------------------
    # UTILIDADES DE IMPORTACION
    # ------------------------------------------------
    def encontrar_columna(
        self,
        encabezados,
        nombres
    ):
        nombres_normalizados = {
            re.sub(
                r"[\s_]+",
                "",
                limpiar_texto(nombre)
            )
            for nombre in nombres
        }

        for indice, encabezado in enumerate(
            encabezados,
            start=1
        ):
            clave = re.sub(
                r"[\s_]+",
                "",
                limpiar_texto(encabezado)
            )

            if clave in nombres_normalizados:
                return indice

        return None

    def canonizar_destino(
        self,
        texto
    ):
        if texto is None:
            return ""

        texto = str(texto).strip()

        if not texto:
            return ""

        clave = normalizar_clave(
            texto
        )

        mapa = {
            normalizar_clave(nombre): nombre
            for nombre in self.gestor.nombres_fijos
        }

        if clave in mapa:
            return mapa[clave]

        # Si el valor trae texto extra, buscar alguno de los 8 destinos.
        for clave_oficial, nombre_oficial in mapa.items():
            if clave_oficial and clave_oficial in clave:
                return nombre_oficial

        # Compatibilidad con Villa Juarez sin "(Asientos)".
        if "villa juarez" in clave:
            return "Villa Juarez (Asientos)"

        return texto

    def inferir_tipo_destino(
        self,
        valor_id_tarjeta,
        nombre_archivo
    ):
        """
        Ejemplos reconocidos:
        CBC - Tepezala
        ISSEA - Calvillo
        Layout - Cosio
        """
        texto = (
            str(valor_id_tarjeta).strip()
            if valor_id_tarjeta is not None
            else ""
        )

        texto = (
            texto
            .replace("–", "-")
            .replace("—", "-")
        )

        tipo = ""
        destino = ""

        coincidencia = re.match(
            r"^\s*(ISSEA|CBC|LAYOUT)\s*[-:]\s*(.+?)\s*$",
            texto,
            flags=re.IGNORECASE
        )

        if coincidencia:
            tipo_raw = coincidencia.group(1).upper()

            if tipo_raw == "LAYOUT":
                tipo = "Layout"
            else:
                tipo = tipo_raw

            destino = coincidencia.group(2).strip()

        else:
            # Si idTarjeta no trae el tipo, intentar inferirlo por el nombre.
            nombre_normalizado = normalizar_clave(
                nombre_archivo
            )

            if "issea" in nombre_normalizado:
                tipo = "ISSEA"
            elif "cbc" in nombre_normalizado:
                tipo = "CBC"
            elif "layout" in nombre_normalizado:
                tipo = "Layout"

            destino = texto

        destino = self.canonizar_destino(
            destino
        )

        return tipo, destino

    def parsear_fecha_texto(
        self,
        texto
    ):
        if texto is None:
            return None

        if isinstance(
            texto,
            datetime
        ):
            return texto.date()

        if isinstance(
            texto,
            date
        ):
            return texto

        valor = str(texto).strip()

        if not valor:
            return None

        formatos = (
            "%d/%m/%Y",
            "%d-%m-%Y",
            "%Y-%m-%d",
            "%d/%m/%y",
            "%d-%m-%y",
        )

        for formato in formatos:
            try:
                return datetime.strptime(
                    valor,
                    formato
                ).date()
            except ValueError:
                pass

        # Formato utilizado por la app:
        # 10-oct-25
        coincidencia = re.fullmatch(
            r"(\d{1,2})[-/\s]"
            r"([A-Za-zÁÉÍÓÚáéíóúÑñ]+)"
            r"[-/\s](\d{2,4})",
            valor
        )

        if coincidencia:
            dia = int(
                coincidencia.group(1)
            )

            mes_texto = normalizar_clave(
                coincidencia.group(2)
            )

            mes = self.MESES_TEXTO.get(
                mes_texto
            )

            anio = int(
                coincidencia.group(3)
            )

            if anio < 100:
                anio += 2000

            if mes:
                try:
                    return date(
                        anio,
                        mes,
                        dia
                    )
                except ValueError:
                    pass

        return None

    def fecha_desde_nombre_archivo(
        self,
        nombre_archivo
    ):
        nombre_base = os.path.splitext(
            os.path.basename(
                nombre_archivo
            )
        )[0]

        # ISSEA/CBC: 021026_CBC_Tepezala.xlsx
        coincidencia = re.match(
            r"^(\d{2})(\d{2})(\d{2})(?:_|-)",
            nombre_base
        )

        if coincidencia:
            dia = int(
                coincidencia.group(1)
            )

            mes = int(
                coincidencia.group(2)
            )

            anio = (
                2000
                + int(
                    coincidencia.group(3)
                )
            )

            try:
                return date(
                    anio,
                    mes,
                    dia
                )
            except ValueError:
                pass

        # Layout:
        # 44_layout 28 de septiembre a 04 de octubre de 2026 COMPLETO.xlsx
        nombre_normalizado = normalizar_clave(
            nombre_base
        )

        coincidencia = re.search(
            r"a\s+(\d{1,2})\s+de\s+"
            r"([a-z]+)\s+de\s+(\d{4})",
            nombre_normalizado
        )

        if coincidencia:
            dia = int(
                coincidencia.group(1)
            )

            mes = self.MESES_TEXTO.get(
                coincidencia.group(2)
            )

            anio = int(
                coincidencia.group(3)
            )

            if mes:
                try:
                    return date(
                        anio,
                        mes,
                        dia
                    )
                except ValueError:
                    pass

        return None

    def obtener_fecha_registro_historico(
        self,
        valor_pp_nombre,
        ruta
    ):
        # 1) Fecha guardada en PP_Nombre.
        fecha = self.parsear_fecha_texto(
            valor_pp_nombre
        )

        if fecha is not None:
            return fecha

        # 2) Fecha que forma parte del nombre del archivo.
        fecha = self.fecha_desde_nombre_archivo(
            os.path.basename(
                ruta
            )
        )

        if fecha is not None:
            return fecha

        # 3) Respaldo: fecha de modificacion del archivo.
        try:
            return datetime.fromtimestamp(
                os.path.getmtime(
                    ruta
                )
            ).date()
        except Exception:
            return datetime.now().date()

    def importar_excels_historicos(self):
        rutas, _ = QFileDialog.getOpenFileNames(
            self,
            (
                "Seleccionar Excel historicos "
                "(puedes elegir varios)"
            ),
            "",
            "Archivos Excel (*.xlsx *.xlsm)"
        )

        if not rutas:
            return

        correctos = 0
        omitidos = 0
        importadas = 0
        filas_omitidas = 0
        errores = []

        for ruta in rutas:
            try:
                resultado = importar_historico_dashboard_servidor(
                    ruta
                )

                correctos += 1
                importadas += int(
                    resultado.get(
                        "filas_importadas",
                        0
                    )
                    or 0
                )
                filas_omitidas += int(
                    resultado.get(
                        "filas_omitidas",
                        0
                    )
                    or 0
                )

            except Exception as error:
                omitidos += 1
                errores.append(
                    f"{os.path.basename(ruta)}: {error}"
                )

        self.cargar_anios()
        self.actualizar_dashboard()

        mensaje = (
            f"Archivos seleccionados: {len(rutas):,}\n"
            f"Archivos procesados: {correctos:,}\n"
            f"Archivos omitidos: {omitidos:,}\n"
            f"Filas con asignacion leidas: {importadas:,}\n"
            f"Filas sin asignacion valida: {filas_omitidas:,}\n\n"
            "Los historicos quedaron guardados en el servidor central.\n"
            "Todas las computadoras veran los mismos datos."
        )

        if errores:
            mensaje += (
                "\n\nDetalles:\n"
                + "\n".join(errores[:8])
            )

        QMessageBox.information(
            self,
            "Historicos importados",
            mensaje
        )

    def borrar_datos_dashboard(self):
        respuesta = QMessageBox.question(
            self,
            "Borrar datos del Dashboard",
            (
                "¿Quieres limpiar todos los datos que actualmente "
                "aparecen en las graficas?\n\n"
                "- Los historicos importados se quitaran del Dashboard.\n"
                "- Las entregas actuales se ocultaran del Dashboard.\n"
                "- NO se liberaran folios.\n"
                "- NO se borraran archivos Excel.\n\n"
                "Las nuevas entregas volveran a aparecer normalmente."
            ),
            QMessageBox.Yes | QMessageBox.No
        )

        if respuesta != QMessageBox.Yes:
            return

        try:
            borrar_dashboard_servidor()

            self.combo_anio.setCurrentIndex(0)
            self.combo_mes.setCurrentIndex(0)
            self.combo_tipo.setCurrentIndex(0)
            self.combo_destino.setCurrentIndex(0)

            self.cargar_anios()
            self.actualizar_dashboard()

            QMessageBox.information(
                self,
                "Dashboard limpio",
                (
                    "El Dashboard central se limpio correctamente.\n\n"
                    "Los folios operativos y los archivos originales "
                    "siguen intactos."
                )
            )

        except Exception as error:
            QMessageBox.critical(
                self,
                "Error",
                (
                    "No fue posible limpiar el Dashboard central.\n\n"
                    f"{error}"
                )
            )

    def volver_menu_folios(self):
        self.close()

        self.gestor.show()
        self.gestor.raise_()
        self.gestor.activateWindow()

    # ------------------------------------------------
    # AÑOS
    # ------------------------------------------------
    def cargar_anios(self):
        valor_actual = (
            self.combo_anio.currentData()
            if self.combo_anio.count() > 0
            else ""
        )

        try:
            anios = obtener_anios_dashboard()
        except Exception:
            anios = []

        self.combo_anio.blockSignals(True)
        self.combo_anio.clear()
        self.combo_anio.addItem("Todos", "")

        for anio in anios:
            self.combo_anio.addItem(
                str(anio),
                str(anio)
            )

        if valor_actual:
            indice = self.combo_anio.findData(
                valor_actual
            )
            if indice >= 0:
                self.combo_anio.setCurrentIndex(
                    indice
                )

        self.combo_anio.blockSignals(False)

    def registro_coincide_filtros(
        self,
        entregado_a,
        tipo_entrega,
        fecha
    ):
        anio_filtro = (
            self.combo_anio.currentData()
            or ""
        )

        mes_filtro = (
            self.combo_mes.currentData()
            or ""
        )

        tipo_filtro = (
            self.combo_tipo.currentData()
            or ""
        )

        destino_filtro = (
            self.combo_destino.currentData()
            or ""
        )

        fecha_texto = (
            str(fecha)[:10]
            if fecha
            else ""
        )

        if (
            anio_filtro
            and not fecha_texto.startswith(
                anio_filtro
            )
        ):
            return False

        if mes_filtro:
            partes = fecha_texto.split(
                "-"
            )

            if (
                len(partes) < 2
                or partes[1] != mes_filtro
            ):
                return False

        if (
            tipo_filtro
            and tipo_entrega != tipo_filtro
        ):
            return False

        if destino_filtro:
            if (
                normalizar_clave(
                    entregado_a
                )
                != normalizar_clave(
                    destino_filtro
                )
            ):
                return False

        return True

    # ------------------------------------------------
    # ACTUALIZAR DASHBOARD
    # ------------------------------------------------
    def actualizar_dashboard(self):
        try:
            datos = obtener_datos_dashboard(
                anio=(
                    self.combo_anio.currentData()
                    or ""
                ),
                mes=(
                    self.combo_mes.currentData()
                    or ""
                ),
                tipo=(
                    self.combo_tipo.currentData()
                    or ""
                ),
                destino=(
                    self.combo_destino.currentData()
                    or ""
                ),
            )

        except Exception:
            datos = {
                "total_periodo": 0,
                "total_asignados_app": 0,
                "total_historicos": 0,
                "total_cargados_actuales": 0,
                "libres_actuales": 0,
                "destinos": [],
                "tipos": [],
            }

        datos_destinos = [
            (
                item.get("nombre", ""),
                int(item.get("cantidad", 0) or 0),
            )
            for item in datos.get("destinos", [])
        ]

        datos_tipos = [
            (
                item.get("nombre", ""),
                int(item.get("cantidad", 0) or 0),
            )
            for item in datos.get("tipos", [])
        ]

        self.label_periodo.setText(
            "Asignados en el periodo: "
            f"{int(datos.get('total_periodo', 0) or 0):,}"
        )

        self.label_actuales.setText(
            "Asignados por la app: "
            f"{int(datos.get('total_asignados_app', 0) or 0):,}"
        )

        self.label_historicos.setText(
            "Historicos importados: "
            f"{int(datos.get('total_historicos', 0) or 0):,}"
        )

        self.label_cargados.setText(
            "Folios cargados actualmente: "
            f"{int(datos.get('total_cargados_actuales', 0) or 0):,}"
        )

        self.label_libres.setText(
            "Folios libres actualmente: "
            f"{int(datos.get('libres_actuales', 0) or 0):,}"
        )

        descripcion_filtro = []
        if self.combo_anio.currentData():
            descripcion_filtro.append(
                self.combo_anio.currentText()
            )
        if self.combo_mes.currentData():
            descripcion_filtro.append(
                self.combo_mes.currentText()
            )
        if self.combo_tipo.currentData():
            descripcion_filtro.append(
                self.combo_tipo.currentText()
            )
        if self.combo_destino.currentData():
            descripcion_filtro.append(
                self.combo_destino.currentText()
            )

        self.label_filtro.setText(
            "Vista actual: "
            + (
                " / ".join(descripcion_filtro)
                if descripcion_filtro
                else "Todos los registros"
            )
        )

        tipo_vista = self.combo_vista.currentText()
        self.grafica_destinos.establecer_tipo(tipo_vista)
        self.grafica_tipos.establecer_tipo(tipo_vista)
        self.grafica_destinos.establecer_datos(datos_destinos)
        self.grafica_tipos.establecer_datos(datos_tipos)


class GestorFolios(QWidget):

    def __init__(self):
        super().__init__()

        self.archivos_cargados = []
        self.dashboard_ventana = None

        self.configurar_ventana()
        self.crear_interfaz()

        # Recupera automáticamente
        # los Excel que estaban siendo utilizados.
        self.cargar_estado_guardado()

    def configurar_ventana(self):
        self.setWindowTitle(
            "Administrador de Folios"
        )

        self.resize(
            760,
            760
        )

    def crear_interfaz(self):

        layout_principal = QVBoxLayout()

        titulo = QLabel(
            "ADMINISTRADOR DE FOLIOS"
        )

        titulo.setAlignment(
            Qt.AlignCenter
        )

        titulo.setStyleSheet("""
            font-size: 24px;
            font-weight: bold;
            margin: 15px;
        """)

        layout_principal.addWidget(
            titulo
        )

        # ARCHIVOS

        grupo_archivo = QGroupBox(
            "Archivos de folios"
        )

        layout_archivo = QVBoxLayout()

        self.label_archivo = QLabel(
            "Ningún archivo cargado"
        )

        self.label_archivo.setWordWrap(
            True
        )

        boton_cargar = QPushButton(
            "Cargar Excel principal"
        )

        boton_cargar.clicked.connect(
            self.cargar_excel
        )

        boton_agregar = QPushButton(
            "Agregar otro Excel"
        )

        boton_agregar.clicked.connect(
            self.agregar_excel
        )

        self.boton_borrar_archivo = QPushButton(
            "Eliminar archivo cargado"
        )

        self.boton_borrar_archivo.clicked.connect(
            self.eliminar_archivo_cargado
        )

        layout_archivo.addWidget(
            self.label_archivo
        )

        layout_archivo.addWidget(
            boton_cargar
        )

        layout_archivo.addWidget(
            boton_agregar
        )

        layout_archivo.addWidget(
            self.boton_borrar_archivo
        )

        grupo_archivo.setLayout(
            layout_archivo
        )

        layout_principal.addWidget(
            grupo_archivo
        )

        # ESTADO

        grupo_estadisticas = QGroupBox(
            "Estado"
        )

        layout_estadisticas = QVBoxLayout()

        self.label_total = QLabel(
            "Folios cargados: 0"
        )

        self.label_entregados = QLabel(
            "Folios entregados: 0"
        )

        self.label_restantes = QLabel(
            "Folios disponibles ISSEA/CBC: 0"
        )

        self.label_restantes.setStyleSheet("""
            font-size: 22px;
            font-weight: bold;
        """)

        self.label_recuperados = QLabel(
            "Folios recuperados por error (solo Layout): 0"
        )

        self.label_layout_total = QLabel(
            "Total disponible para Layout: 0"
        )

        layout_estadisticas.addWidget(
            self.label_total
        )

        layout_estadisticas.addWidget(
            self.label_entregados
        )

        layout_estadisticas.addWidget(
            self.label_restantes
        )

        layout_estadisticas.addWidget(
            self.label_recuperados
        )

        layout_estadisticas.addWidget(
            self.label_layout_total
        )

        grupo_estadisticas.setLayout(
            layout_estadisticas
        )

        layout_principal.addWidget(
            grupo_estadisticas
        )

        # GENERAR ENTREGA

        grupo_generar = QGroupBox(
            "Generar entrega"
        )

        layout_generar = QVBoxLayout()

        fila_cantidad = QHBoxLayout()

        etiqueta_cantidad = QLabel(
            "Folios requeridos:"
        )

        self.spin_cantidad = QSpinBox()

        self.spin_cantidad.setMinimum(1)
        self.spin_cantidad.setMaximum(1000000)
        self.spin_cantidad.setValue(1)

        fila_cantidad.addWidget(
            etiqueta_cantidad
        )

        fila_cantidad.addWidget(
            self.spin_cantidad
        )

        layout_generar.addLayout(
            fila_cantidad
        )

        # TIPO DE ENTREGA

        fila_tipo = QHBoxLayout()

        etiqueta_tipo = QLabel(
            "Tipo:"
        )

        self.radio_issea = QRadioButton(
            "ISSEA"
        )

        self.radio_cbc = QRadioButton(
            "CBC"
        )

        self.radio_layout = QRadioButton(
            "Layout"
        )

        self.grupo_tipo = QButtonGroup(
            self
        )

        self.grupo_tipo.addButton(
            self.radio_issea
        )

        self.grupo_tipo.addButton(
            self.radio_cbc
        )

        self.grupo_tipo.addButton(
            self.radio_layout
        )

        self.nombres_fijos = [
            "Calvillo",
            "Cosio",
            "Pabellon de Arteaga",
            "Palomino Dena",
            "San Francisco de los Romo",
            "San Jose de Gracia",
            "Tepezala",
            "Villa Juarez (Asientos)",
        ]

        self.radio_issea.toggled.connect(
            self.actualizar_campo_nombre
        )

        self.radio_cbc.toggled.connect(
            self.actualizar_campo_nombre
        )

        self.radio_layout.toggled.connect(
            self.actualizar_campo_nombre
        )

        fila_tipo.addWidget(
            etiqueta_tipo
        )

        fila_tipo.addWidget(
            self.radio_issea
        )

        fila_tipo.addWidget(
            self.radio_cbc
        )

        fila_tipo.addWidget(
            self.radio_layout
        )

        fila_tipo.addStretch()

        layout_generar.addLayout(
            fila_tipo
        )

        fila_persona = QHBoxLayout()

        self.etiqueta_persona = QLabel(
            "Entregado a:"
        )

        self.input_entregado = QLineEdit()

        self.input_entregado.setPlaceholderText(
            "Nombre de la persona"
        )

        self.combo_entregado = QComboBox()
        self.combo_entregado.addItems([
            "Calvillo",
            "Cosio",
            "Pabellon de Arteaga",
            "Palomino Dena",
            "San Francisco de los Romo",
            "San Jose de Gracia",
            "Tepezala",
            "Villa Juarez (Asientos)",
        ])
        self.combo_entregado.setVisible(False)

        fila_persona.addWidget(
            self.etiqueta_persona
        )

        fila_persona.addWidget(
            self.input_entregado
        )

        fila_persona.addWidget(
            self.combo_entregado
        )

        layout_generar.addLayout(
            fila_persona
        )

        # PERIODO DEL LAYOUT
        # Solo se muestra cuando se selecciona "Layout".
        self.grupo_fechas_layout = QGroupBox(
            "Periodo del Layout"
        )

        fila_fechas_layout = QHBoxLayout()

        etiqueta_fecha_inicio = QLabel(
            "Fecha de inicio:"
        )

        self.fecha_inicio_layout = QDateEdit()
        self.fecha_inicio_layout.setCalendarPopup(True)
        self.fecha_inicio_layout.setDisplayFormat(
            "dd/MM/yyyy"
        )
        self.fecha_inicio_layout.setDate(
            QDate.currentDate()
        )

        etiqueta_fecha_corte = QLabel(
            "Fecha de corte:"
        )

        self.fecha_corte_layout = QDateEdit()
        self.fecha_corte_layout.setCalendarPopup(True)
        self.fecha_corte_layout.setDisplayFormat(
            "dd/MM/yyyy"
        )
        self.fecha_corte_layout.setDate(
            QDate.currentDate()
        )

        self.fecha_inicio_layout.dateChanged.connect(
            self.ajustar_fecha_corte_layout
        )

        fila_fechas_layout.addWidget(
            etiqueta_fecha_inicio
        )
        fila_fechas_layout.addWidget(
            self.fecha_inicio_layout
        )
        fila_fechas_layout.addWidget(
            etiqueta_fecha_corte
        )
        fila_fechas_layout.addWidget(
            self.fecha_corte_layout
        )

        self.grupo_fechas_layout.setLayout(
            fila_fechas_layout
        )
        self.grupo_fechas_layout.setVisible(False)

        layout_generar.addWidget(
            self.grupo_fechas_layout
        )

        self.boton_generar = QPushButton(
            "GENERAR EXCEL"
        )

        self.boton_generar.setEnabled(
            False
        )

        self.boton_generar.setMinimumHeight(
            45
        )

        self.boton_generar.setStyleSheet("""
            font-size: 16px;
            font-weight: bold;
        """)

        self.boton_generar.clicked.connect(
            self.generar_excel
        )

        layout_generar.addWidget(
            self.boton_generar
        )

        self.boton_generar_layout = QPushButton(
            "GENERAR EXCEL LAYOUT CON FOLIOS"
        )
        self.boton_generar_layout.setMinimumHeight(45)
        self.boton_generar_layout.setVisible(False)
        self.boton_generar_layout.clicked.connect(
            self.generar_excel_layout
        )
        layout_generar.addWidget(
            self.boton_generar_layout
        )

        self.boton_dividir_layout = QPushButton(
            "DIVIDIR EXCEL LAYOUT EN 8"
        )
        self.boton_dividir_layout.setMinimumHeight(40)
        self.boton_dividir_layout.setVisible(False)
        self.boton_dividir_layout.clicked.connect(
            self.dividir_excel_layout
        )
        layout_generar.addWidget(
            self.boton_dividir_layout
        )

        self.boton_control = QPushButton(
            "CONTROL DE DISPERSION"
        )

        self.boton_control.setMinimumHeight(40)
        self.boton_control.clicked.connect(
            self.exportar_control_asignaciones
        )

        layout_generar.addWidget(
            self.boton_control
        )

        self.boton_errores = QPushButton(
            "REGISTRAR / VER ERRORES"
        )

        self.boton_errores.setMinimumHeight(40)
        self.boton_errores.clicked.connect(
            self.registrar_ver_errores
        )

        layout_generar.addWidget(
            self.boton_errores
        )

        self.boton_dashboard = QPushButton(
            "DASHBOARD"
        )

        self.boton_dashboard.setMinimumHeight(
            40
        )

        self.boton_dashboard.clicked.connect(
            self.abrir_dashboard
        )

        layout_generar.addWidget(
            self.boton_dashboard
        )

        grupo_generar.setLayout(
            layout_generar
        )

        layout_principal.addWidget(
            grupo_generar
        )

        self.setLayout(
            layout_principal
        )

    # ------------------------------------------------
    # CAMBIAR CAMPO DE NOMBRE SEGÚN TIPO
    # ------------------------------------------------

    def actualizar_campo_nombre(self):
        boton_tipo = self.grupo_tipo.checkedButton()

        if boton_tipo is None:
            self.combo_entregado.setVisible(False)
            self.input_entregado.setVisible(True)
            self.etiqueta_persona.setVisible(True)
            self.boton_generar.setVisible(True)
            self.boton_generar_layout.setVisible(False)
            self.boton_dividir_layout.setVisible(False)
            self.grupo_fechas_layout.setVisible(False)
            return

        tipo_entrega = boton_tipo.text()

        if tipo_entrega in ("ISSEA", "CBC"):
            self.input_entregado.clear()
            self.input_entregado.setVisible(False)
            self.combo_entregado.setVisible(True)
            self.etiqueta_persona.setVisible(True)

            self.boton_generar.setVisible(True)
            self.boton_generar_layout.setVisible(False)
            self.boton_dividir_layout.setVisible(False)
            self.grupo_fechas_layout.setVisible(False)

        else:
            # Layout trabaja a partir de un Excel externo que ya contiene
            # la información de cada registro. El destino se obtiene de
            # una columna del propio archivo.
            self.combo_entregado.setVisible(False)
            self.input_entregado.setVisible(False)
            self.etiqueta_persona.setVisible(False)

            self.boton_generar.setVisible(False)
            self.boton_generar_layout.setVisible(True)
            self.boton_dividir_layout.setVisible(True)
            self.grupo_fechas_layout.setVisible(True)

    def ajustar_fecha_corte_layout(self, fecha_inicio):
        """
        Impide que la fecha de corte quede antes de la fecha de inicio.
        """
        self.fecha_corte_layout.setMinimumDate(
            fecha_inicio
        )

        if self.fecha_corte_layout.date() < fecha_inicio:
            self.fecha_corte_layout.setDate(
                fecha_inicio
            )

    # ------------------------------------------------
    # DASHBOARD
    # ------------------------------------------------

    def abrir_dashboard(self):
        if (
            self.dashboard_ventana is None
            or not self.dashboard_ventana.isVisible()
        ):
            self.dashboard_ventana = DashboardFolios(
                self
            )

            self.dashboard_ventana.show()

        else:
            self.dashboard_ventana.cargar_anios()
            self.dashboard_ventana.actualizar_dashboard()
            self.dashboard_ventana.raise_()
            self.dashboard_ventana.activateWindow()

    def actualizar_dashboard_si_abierto(self):
        if (
            self.dashboard_ventana is not None
            and self.dashboard_ventana.isVisible()
        ):
            self.dashboard_ventana.cargar_anios()
            self.dashboard_ventana.actualizar_dashboard()

    # ------------------------------------------------
    # GUARDAR ARCHIVOS ACTIVOS
    # ------------------------------------------------
    # GUARDAR ARCHIVOS ACTIVOS
    # ------------------------------------------------

    def guardar_estado_activo(self):
        conexion = conectar_bd()
        cursor = conexion.cursor()

        cursor.execute("""
            DELETE FROM archivos_activos
        """)

        for orden, archivo in enumerate(
            self.archivos_cargados,
            start=1
        ):
            cursor.execute("""
                INSERT INTO archivos_activos (
                    archivo_id,
                    ruta,
                    orden
                )
                VALUES (?, ?, ?)
            """, (
                archivo["archivo_id"],
                archivo["ruta"],
                orden
            ))

        conexion.commit()
        conexion.close()

    # ------------------------------------------------
    # RECUPERAR ARCHIVOS AL ABRIR LA APP
    # ------------------------------------------------

    def cargar_estado_guardado(self):

        conexion = conectar_bd()
        cursor = conexion.cursor()

        cursor.execute("""
            SELECT
                aa.archivo_id,
                aa.ruta,
                COALESCE(
                    a.hash_contenido,
                    a.hash_archivo
                ) AS hash_contenido
            FROM archivos_activos aa

            INNER JOIN archivos a
            ON a.id = aa.archivo_id

            ORDER BY aa.orden ASC
        """)

        registros = cursor.fetchall()

        conexion.close()

        if not registros:
            self.actualizar_contadores()
            self.actualizar_dashboard_si_abierto()
            return

        archivos_recuperados = []

        problemas = []

        for (
            archivo_id,
            ruta,
            hash_guardado
        ) in registros:

            # Si el archivo ya no existe
            if not os.path.exists(ruta):

                problemas.append(
                    (
                        os.path.basename(ruta)
                        + " ya no se encuentra "
                        + "en su ubicación original."
                    )
                )

                continue

            try:

                # Comprobar que el Excel no haya sido
                # modificado desde que se registró.
                hash_actual = calcular_hash(
                    ruta
                )

                if hash_actual != hash_guardado:

                    problemas.append(
                        (
                            os.path.basename(ruta)
                            + " fue modificado y "
                            + "no se cargó automáticamente."
                        )
                    )

                    continue

                (
                    hoja,
                    columna_folio,
                    filas_validas,
                    encabezados
                ) = analizar_excel(
                    ruta
                )

                archivo = {
                    "ruta": ruta,
                    "archivo_id": archivo_id,
                    "hash": hash_actual,
                    "nombre": os.path.basename(
                        ruta
                    ),
                    "hoja": hoja,
                    "columna_folio": columna_folio,
                    "filas_validas": filas_validas,
                    "encabezados": encabezados
                }

                archivos_recuperados.append(
                    archivo
                )

            except Exception as error:

                problemas.append(
                    (
                        os.path.basename(ruta)
                        + f": {error}"
                    )
                )

        self.archivos_cargados = (
            archivos_recuperados
        )

        # Actualizamos la tabla para eliminar
        # archivos que ya no existen.
        self.guardar_estado_activo()

        self.actualizar_contadores()
        self.actualizar_dashboard_si_abierto()

        if problemas:

            QMessageBox.warning(
                self,
                "Algunos archivos no pudieron cargarse",
                "\n\n".join(
                    problemas
                )
            )

    # ------------------------------------------------
    # REGISTRAR EXCEL
    # ------------------------------------------------

    def registrar_archivo(
        self,
        ruta
    ):
        """
        Registra cada archivo físico como un lote independiente.

        Antes el programa identificaba un Excel únicamente por el hash de
        su contenido. Eso provocaba que un archivo nuevo pudiera ser tratado
        como el mismo lote anterior y sus 2,000 folios no se sumaran.

        Ahora se conserva:
        - hash_contenido: para saber si el archivo cambió.
        - ruta_origen: para distinguir lotes físicos diferentes.
        - hash_archivo: identificador interno único del lote.
        """
        ruta_absoluta = os.path.abspath(
            ruta
        )

        hash_contenido = calcular_hash(
            ruta
        )

        (
            hoja,
            columna_folio,
            filas_validas,
            encabezados
        ) = analizar_excel(
            ruta
        )

        if not filas_validas:
            raise ValueError(
                "No se encontraron folios en el archivo."
            )

        conexion = conectar_bd()
        cursor = conexion.cursor()

        # 1. Si esta misma ruta y este mismo contenido ya fueron registrados,
        # reutilizar ese lote para conservar su historial.
        cursor.execute("""
            SELECT id
            FROM archivos
            WHERE ruta_origen = ?
              AND hash_contenido = ?
            ORDER BY id DESC
            LIMIT 1
        """, (
            ruta_absoluta,
            hash_contenido
        ))

        registro = cursor.fetchone()

        if registro is not None:
            archivo_id = registro[0]

        else:
            # 2. Compatibilidad con registros viejos que aún no tenían ruta.
            cursor.execute("""
                SELECT id
                FROM archivos
                WHERE (
                    hash_contenido = ?
                    OR hash_archivo = ?
                )
                  AND (
                    ruta_origen IS NULL
                    OR ruta_origen = ''
                )
                ORDER BY id ASC
                LIMIT 1
            """, (
                hash_contenido,
                hash_contenido
            ))

            registro_legacy = cursor.fetchone()

            if registro_legacy is not None:
                archivo_id = registro_legacy[0]

                cursor.execute("""
                    UPDATE archivos
                    SET hash_contenido = ?,
                        ruta_origen = ?,
                        nombre = ?,
                        hoja = ?,
                        columna_folio = ?,
                        total_folios = ?
                    WHERE id = ?
                """, (
                    hash_contenido,
                    ruta_absoluta,
                    os.path.basename(ruta),
                    hoja,
                    columna_folio,
                    len(filas_validas),
                    archivo_id
                ))

                conexion.commit()

            else:
                # 3. Nuevo lote.
                # El hash interno incluye ruta + contenido para permitir
                # archivos distintos aunque tengan exactamente los mismos datos.
                clave_lote = hashlib.sha256(
                    (
                        hash_contenido
                        + "|"
                        + os.path.normcase(ruta_absoluta)
                    ).encode("utf-8")
                ).hexdigest()

                # En el caso extremadamente raro de que ya exista la clave
                # pero no haya coincidido ruta+contenido, añadir un sufijo.
                cursor.execute("""
                    SELECT id
                    FROM archivos
                    WHERE hash_archivo = ?
                """, (
                    clave_lote,
                ))

                if cursor.fetchone() is not None:
                    clave_lote = hashlib.sha256(
                        (
                            clave_lote
                            + "|"
                            + datetime.now().isoformat()
                        ).encode("utf-8")
                    ).hexdigest()

                cursor.execute("""
                    INSERT INTO archivos (
                        hash_archivo,
                        hash_contenido,
                        ruta_origen,
                        nombre,
                        hoja,
                        columna_folio,
                        total_folios
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (
                    clave_lote,
                    hash_contenido,
                    ruta_absoluta,
                    os.path.basename(ruta),
                    hoja,
                    columna_folio,
                    len(filas_validas)
                ))

                archivo_id = cursor.lastrowid
                conexion.commit()

        conexion.close()

        return {
            "ruta": ruta_absoluta,
            "archivo_id": archivo_id,
            "hash": hash_contenido,
            "nombre": os.path.basename(
                ruta
            ),
            "hoja": hoja,
            "columna_folio": columna_folio,
            "filas_validas": filas_validas,
            "encabezados": encabezados
        }

    # ------------------------------------------------
    # CARGAR EXCEL PRINCIPAL
    # ------------------------------------------------

    def cargar_excel(self):

        ruta, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar archivo Excel",
            "",
            "Archivos Excel (*.xlsx *.xlsm)"
        )

        if not ruta:
            return

        try:
            archivo = self.registrar_archivo(
                ruta
            )

            for existente in self.archivos_cargados:
                if (
                    existente["archivo_id"]
                    == archivo["archivo_id"]
                ):
                    QMessageBox.warning(
                        self,
                        "Archivo ya cargado",
                        (
                            "Ese archivo ya está cargado "
                            "en esta computadora.\n\n"
                            "El servidor no será modificado."
                        )
                    )
                    return

            if self.archivos_cargados:
                encabezados_principal = (
                    self.archivos_cargados[0][
                        "encabezados"
                    ]
                )

                if (
                    encabezados_principal
                    != archivo["encabezados"]
                ):
                    QMessageBox.warning(
                        self,
                        "Formato diferente",
                        (
                            "El nuevo Excel no tiene las mismas "
                            "columnas que el archivo principal.\n\n"
                            "No se enviará al servidor."
                        )
                    )
                    return

            resultado_servidor = cargar_lote(
                ruta
            )

            self.archivos_cargados.append(
                archivo
            )

            self.guardar_estado_activo()
            self.actualizar_contadores()
            self.actualizar_dashboard_si_abierto()

            folios_nuevos = int(
                resultado_servidor.get(
                    "folios_cargados",
                    0
                )
                or 0
            )

            folios_existentes = int(
                resultado_servidor.get(
                    "folios_existentes",
                    0
                )
                or 0
            )

            if folios_nuevos > 0:
                detalle_servidor = (
                    f"Folios agregados al servidor: "
                    f"{folios_nuevos:,}"
                )
            elif folios_existentes > 0:
                detalle_servidor = (
                    "El lote ya existía en el servidor. "
                    "No se duplicaron sus folios."
                )
            else:
                detalle_servidor = str(
                    resultado_servidor.get(
                        "mensaje",
                        "Carga confirmada por el servidor."
                    )
                )

            QMessageBox.information(
                self,
                "Archivo cargado",
                (
                    f"Se cargó correctamente:\n"
                    f"{archivo['nombre']}\n\n"
                    f"{detalle_servidor}\n\n"
                    "La información central fue actualizada."
                )
            )

        except Exception as error:
            self.actualizar_contadores()

            QMessageBox.critical(
                self,
                "Error",
                (
                    "No fue posible cargar "
                    "el Excel en el servidor.\n\n"
                    f"{error}"
                )
            )

    # ------------------------------------------------
    # AGREGAR EXCEL
    # ------------------------------------------------

    def agregar_excel(self):

        ruta, _ = QFileDialog.getOpenFileName(
            self,
            "Agregar archivo de folios",
            "",
            "Archivos Excel (*.xlsx *.xlsm)"
        )

        if not ruta:
            return False

        try:
            archivo = self.registrar_archivo(
                ruta
            )

            for existente in self.archivos_cargados:
                if (
                    existente["archivo_id"]
                    == archivo["archivo_id"]
                ):
                    QMessageBox.warning(
                        self,
                        "Archivo ya cargado",
                        (
                            "Ese archivo ya está cargado "
                            "en esta computadora.\n\n"
                            "El servidor no será modificado."
                        )
                    )
                    return False

            if self.archivos_cargados:
                encabezados_principal = (
                    self.archivos_cargados[0][
                        "encabezados"
                    ]
                )

                if (
                    encabezados_principal
                    != archivo["encabezados"]
                ):
                    QMessageBox.warning(
                        self,
                        "Formato diferente",
                        (
                            "El nuevo Excel no tiene las mismas "
                            "columnas que el archivo principal.\n\n"
                            "Para combinar los folios, ambos "
                            "archivos deben tener la misma "
                            "estructura.\n\n"
                            "No se enviará al servidor."
                        )
                    )
                    return False

            resultado_servidor = cargar_lote(
                ruta
            )

            self.archivos_cargados.append(
                archivo
            )

            self.guardar_estado_activo()
            self.actualizar_contadores()
            self.actualizar_dashboard_si_abierto()

            folios_nuevos = int(
                resultado_servidor.get(
                    "folios_cargados",
                    0
                )
                or 0
            )

            folios_existentes = int(
                resultado_servidor.get(
                    "folios_existentes",
                    0
                )
                or 0
            )

            resumen = obtener_resumen()

            total_disponible = int(
                resumen.get(
                    "folios_disponibles",
                    0
                )
                or 0
            )

            if folios_nuevos > 0:
                detalle_lote = (
                    f"Folios nuevos agregados: "
                    f"{folios_nuevos:,}"
                )
            elif folios_existentes > 0:
                detalle_lote = (
                    "El lote ya estaba registrado en el "
                    "servidor y no se duplicó."
                )
            else:
                detalle_lote = str(
                    resultado_servidor.get(
                        "mensaje",
                        "Carga confirmada por el servidor."
                    )
                )

            QMessageBox.information(
                self,
                "Excel agregado",
                (
                    f"Archivo: {archivo['nombre']}\n\n"
                    f"{detalle_lote}\n"
                    f"Total disponible ISSEA/CBC "
                    f"en el servidor: "
                    f"{total_disponible:,}"
                )
            )

            return True

        except Exception as error:
            self.actualizar_contadores()

            QMessageBox.critical(
                self,
                "Error",
                (
                    "No fue posible agregar "
                    "el Excel al servidor.\n\n"
                    f"{error}"
                )
            )

            return False

    # ------------------------------------------------
    # ELIMINAR ARCHIVO CARGADO
    # ------------------------------------------------

    def eliminar_archivo_cargado(self):
        """
        Desactiva un lote en el servidor central.

        No borra el Excel maestro, los folios asignados ni el historial.
        Los folios libres de ese lote dejan de formar parte del pool.
        Si el mismo Excel se vuelve a cargar, el lote se reactiva.
        """
        try:
            resumen = obtener_resumen()
        except Exception as error:
            QMessageBox.critical(
                self,
                "Servidor no disponible",
                str(error)
            )
            return

        lotes = resumen.get(
            "lotes_activos",
            []
        ) or []

        if not lotes:
            QMessageBox.information(
                self,
                "Sin lotes",
                "No hay lotes activos para desactivar."
            )
            return

        opciones = []
        for lote in lotes:
            opciones.append(
                (
                    f"{lote.get('archivo', 'Archivo')} — "
                    f"{int(lote.get('disponibles', 0) or 0):,} normales / "
                    f"{int(lote.get('recuperados', 0) or 0):,} recuperados"
                )
            )

        seleccion, aceptado = QInputDialog.getItem(
            self,
            "Eliminar archivo cargado",
            (
                "Selecciona el lote que quieres quitar "
                "del pool central:"
            ),
            opciones,
            0,
            False
        )

        if not aceptado or not seleccion:
            return

        indice = opciones.index(seleccion)
        lote = lotes[indice]

        confirmacion = QMessageBox.question(
            self,
            "Confirmar desactivacion",
            (
                f"¿Quieres desactivar este lote?\n\n"
                f"{lote.get('archivo', '')}\n\n"
                "No se borraran entregas ni historial. "
                "Sus folios libres dejaran de estar disponibles."
            ),
            QMessageBox.Yes | QMessageBox.No
        )

        if confirmacion != QMessageBox.Yes:
            return

        try:
            desactivar_lote_servidor(
                lote.get("id")
            )

            nombre_lote = lote.get(
                "archivo",
                ""
            )

            self.archivos_cargados = [
                archivo
                for archivo in self.archivos_cargados
                if archivo.get("nombre") != nombre_lote
            ]

            self.guardar_estado_activo()
            self.actualizar_contadores()
            self.actualizar_dashboard_si_abierto()

            QMessageBox.information(
                self,
                "Lote desactivado",
                (
                    f"{nombre_lote} se desactivo correctamente.\n\n"
                    "El archivo maestro y todo su historial siguen intactos."
                )
            )

        except Exception as error:
            QMessageBox.critical(
                self,
                "Error",
                (
                    "No fue posible desactivar el lote.\n\n"
                    f"{error}"
                )
            )

    def obtener_usados(
        self,
        archivo_id
    ):

        conexion = conectar_bd()

        cursor = conexion.cursor()

        cursor.execute("""
            SELECT fila_excel
            FROM folios_usados
            WHERE archivo_id = ?
        """, (
            archivo_id,
        ))

        usados = {
            fila[0]
            for fila
            in cursor.fetchall()
        }

        conexion.close()

        return usados

    # ------------------------------------------------
    # OBTENER DISPONIBLES
    # ------------------------------------------------

    def obtener_disponibles_archivo(
        self,
        archivo,
        incluir_errores=False
    ):
        """
        Devuelve folios actualmente libres.

        ISSEA/CBC: incluir_errores=False. Los folios que alguna vez
        fueron devueltos por error quedan reservados para Layout.

        Layout: incluir_errores=True. Puede reutilizar primero los
        recuperados y después continuar con folios normales.
        """
        usados = self.obtener_usados(
            archivo["archivo_id"]
        )

        errores = self.obtener_errores_archivo(
            archivo["archivo_id"]
        )

        disponibles = []

        for fila in archivo["filas_validas"]:
            if fila in usados:
                continue

            if not incluir_errores and fila in errores:
                continue

            disponibles.append(fila)

        return disponibles

    def obtener_recuperados_disponibles_archivo(
        self,
        archivo
    ):
        """Folios con error que ya están libres y son exclusivos para Layout."""
        usados = self.obtener_usados(
            archivo["archivo_id"]
        )

        errores = self.obtener_errores_archivo(
            archivo["archivo_id"]
        )

        return [
            fila
            for fila in archivo["filas_validas"]
            if fila in errores and fila not in usados
        ]

    # ------------------------------------------------
    # ACTUALIZAR INFORMACIÓN
    # ------------------------------------------------
    # ACTUALIZAR INFORMACIÓN
    # ------------------------------------------------

    def actualizar_contadores(self):
        try:
            resumen = obtener_resumen()
            lotes = resumen.get(
                "lotes_activos",
                []
            ) or []

            textos = []
            for numero, lote in enumerate(
                lotes,
                start=1
            ):
                textos.append(
                    (
                        f"{numero}. {lote.get('archivo', 'Archivo')} — "
                        f"{int(lote.get('disponibles', 0) or 0):,} normales / "
                        f"{int(lote.get('recuperados', 0) or 0):,} recuperados"
                    )
                )

            self.label_archivo.setText(
                "\n".join(textos)
                if textos
                else "Ningun lote activo en el servidor"
            )

            total = int(
                resumen.get("total_folios", 0)
                or 0
            )
            asignados = int(
                resumen.get("folios_asignados", 0)
                or 0
            )
            disponibles = int(
                resumen.get("folios_disponibles", 0)
                or 0
            )
            recuperados = int(
                resumen.get("folios_recuperados_error", 0)
                or 0
            )
            layout = int(
                resumen.get("folios_disponibles_layout", 0)
                or 0
            )

            self.label_total.setText(
                f"Folios cargados: {total:,}"
            )
            self.label_entregados.setText(
                f"Folios asignados actualmente: {asignados:,}"
            )
            self.label_restantes.setText(
                f"Folios disponibles ISSEA/CBC: {disponibles:,}"
            )
            self.label_recuperados.setText(
                "Folios recuperados por error (solo Layout): "
                f"{recuperados:,}"
            )
            self.label_layout_total.setText(
                f"Total disponible para Layout: {layout:,}"
            )

            self.boton_generar.setEnabled(
                disponibles > 0
            )
            self.boton_generar_layout.setEnabled(
                layout > 0
            )
            self.boton_borrar_archivo.setEnabled(
                len(lotes) > 0
            )

        except Exception:
            self.label_archivo.setText(
                "Servidor no disponible"
            )
            self.label_total.setText(
                "Folios cargados: SERVIDOR NO DISPONIBLE"
            )
            self.label_entregados.setText(
                "Folios asignados actualmente: SERVIDOR NO DISPONIBLE"
            )
            self.label_restantes.setText(
                "Folios disponibles ISSEA/CBC: SERVIDOR NO DISPONIBLE"
            )
            self.label_recuperados.setText(
                "Folios recuperados por error (solo Layout): SERVIDOR NO DISPONIBLE"
            )
            self.label_layout_total.setText(
                "Total disponible para Layout: SERVIDOR NO DISPONIBLE"
            )
            self.boton_generar.setEnabled(False)
            self.boton_generar_layout.setEnabled(False)
            self.boton_borrar_archivo.setEnabled(False)

    def copiar_celda(
        self,
        celda_origen,
        celda_nueva
    ):

        celda_nueva.value = (
            celda_origen.value
        )

        if celda_origen.has_style:

            celda_nueva._style = copy(
                celda_origen._style
            )

        celda_nueva.number_format = (
            celda_origen.number_format
        )

        celda_nueva.font = copy(
            celda_origen.font
        )

        celda_nueva.fill = copy(
            celda_origen.fill
        )

        celda_nueva.border = copy(
            celda_origen.border
        )

        celda_nueva.alignment = copy(
            celda_origen.alignment
        )

        celda_nueva.protection = copy(
            celda_origen.protection
        )

    # ------------------------------------------------
    # CREAR EXCEL COMBINADO
    # ------------------------------------------------

    def copiar_excel_multiple(
        self,
        selecciones,
        ruta_salida,
        nombre_id_tarjeta=None,
        fecha_pp_nombre=None
    ):

        libro_nuevo = Workbook()

        hoja_nueva = (
            libro_nuevo.active
        )

        primer_archivo = (
            selecciones[
                0
            ]["archivo"]
        )

        libro_primero = load_workbook(
            primer_archivo[
                "ruta"
            ],
            data_only=False
        )

        hoja_primera = (
            libro_primero[
                primer_archivo[
                    "hoja"
                ]
            ]
        )

        hoja_nueva.title = (
            hoja_primera.title
        )

        # Encabezados

        for celda_origen in (
            hoja_primera[1]
        ):

            celda_nueva = (
                hoja_nueva.cell(
                    row=1,
                    column=(
                        celda_origen.column
                    )
                )
            )

            self.copiar_celda(
                celda_origen,
                celda_nueva
            )

        # Localizar la columna idTarjeta del formato maestro.
        # Ahí se escribirá: TIPO - NOMBRE.
        columna_id_tarjeta = None

        # Localizar PP_Nombre. Para ISSEA/CBC se escribirá aquí
        # la fecha automática con formato 10-oct-25.
        columna_pp_nombre = None

        for posicion, celda in enumerate(
            hoja_primera[1],
            start=1
        ):
            encabezado = limpiar_texto(celda.value)

            if encabezado == "idtarjeta":
                columna_id_tarjeta = posicion

            encabezado_normalizado = re.sub(
                r"[\s_]+",
                "",
                encabezado
            )

            if encabezado_normalizado == "ppnombre":
                columna_pp_nombre = posicion

        # Ancho de columnas

        for letra, dimension in (
            hoja_primera
            .column_dimensions
            .items()
        ):

            hoja_nueva.column_dimensions[
                letra
            ].width = (
                dimension.width
            )

        libro_primero.close()

        fila_destino = 2

        # Copiar folios

        for seleccion in selecciones:

            archivo = (
                seleccion[
                    "archivo"
                ]
            )

            filas = (
                seleccion[
                    "filas"
                ]
            )

            libro_origen = load_workbook(
                archivo[
                    "ruta"
                ],
                data_only=False
            )

            hoja_origen = (
                libro_origen[
                    archivo[
                        "hoja"
                    ]
                ]
            )

            for fila_original in filas:

                for celda_origen in (
                    hoja_origen[
                        fila_original
                    ]
                ):

                    celda_nueva = (
                        hoja_nueva.cell(
                            row=fila_destino,
                            column=(
                                celda_origen
                                .column
                            )
                        )
                    )

                    self.copiar_celda(
                        celda_origen,
                        celda_nueva
                    )

                # Escribir el tipo y el nombre en idTarjeta.
                if (
                    nombre_id_tarjeta
                    and columna_id_tarjeta is not None
                ):
                    hoja_nueva.cell(
                        row=fila_destino,
                        column=columna_id_tarjeta
                    ).value = nombre_id_tarjeta

                # Solo las entregas ISSEA/CBC envían fecha_pp_nombre.
                if (
                    fecha_pp_nombre
                    and columna_pp_nombre is not None
                ):
                    hoja_nueva.cell(
                        row=fila_destino,
                        column=columna_pp_nombre
                    ).value = fecha_pp_nombre

                altura = (
                    hoja_origen
                    .row_dimensions[
                        fila_original
                    ]
                    .height
                )

                if altura is not None:

                    hoja_nueva.row_dimensions[
                        fila_destino
                    ].height = altura

                fila_destino += 1

            libro_origen.close()

        libro_nuevo.save(
            ruta_salida
        )

    # ------------------------------------------------
    # TOTAL DISPONIBLE
    # ------------------------------------------------

    def calcular_total_disponible(
        self,
        incluir_errores=False
    ):

        total = 0

        for archivo in self.archivos_cargados:
            disponibles = self.obtener_disponibles_archivo(
                archivo,
                incluir_errores=incluir_errores
            )
            total += len(disponibles)

        return total

    # ------------------------------------------------
    # PEDIR OTRO EXCEL SI FALTAN FOLIOS
    # ------------------------------------------------

    def pedir_archivos_hasta_completar(
        self,
        cantidad,
        incluir_errores=False
    ):

        while True:

            total_disponible = self.calcular_total_disponible(
                incluir_errores=incluir_errores
            )

            if total_disponible >= cantidad:
                return True

            faltantes = cantidad - total_disponible

            if incluir_errores:
                detalle_modo = (
                    "Para Layout se consideran primero los folios "
                    "recuperados por error y después los folios normales."
                )
            else:
                detalle_modo = (
                    "Para ISSEA/CBC no se utilizan folios recuperados "
                    "por error."
                )

            respuesta = QMessageBox.question(
                self,
                "Faltan folios",
                (
                    f"Se requieren {cantidad:,} folios.\n\n"
                    f"Actualmente hay {total_disponible:,} disponibles "
                    f"para este modo.\n\n"
                    f"Faltan {faltantes:,} folios.\n\n"
                    f"{detalle_modo}\n\n"
                    "¿Deseas agregar otro archivo Excel para completar?"
                ),
                QMessageBox.Yes | QMessageBox.No
            )

            if respuesta == QMessageBox.No:
                return False

            agregado = self.agregar_excel()

            if not agregado:
                return False

    # ------------------------------------------------
    # CONSTRUIR LA ENTREGA ISSEA / CBC
    # ------------------------------------------------

    def construir_seleccion(
        self,
        cantidad,
        incluir_errores=False
    ):

        faltan_por_tomar = cantidad
        selecciones = []

        for archivo in self.archivos_cargados:

            disponibles = self.obtener_disponibles_archivo(
                archivo,
                incluir_errores=incluir_errores
            )

            cantidad_tomar = min(
                faltan_por_tomar,
                len(disponibles)
            )

            if cantidad_tomar > 0:

                filas_tomadas = disponibles[:cantidad_tomar]

                selecciones.append(
                    {
                        "archivo": archivo,
                        "filas": filas_tomadas
                    }
                )

                faltan_por_tomar -= cantidad_tomar

            if faltan_por_tomar == 0:
                break

        return selecciones

    def construir_pool_layout(
        self,
        cantidad
    ):
        """
        Layout consume primero folios recuperados por error y, si faltan,
        continúa con folios normales en el orden original de los Excel.
        """
        candidatos = []

        # 1) Recuperados por error, exclusivos para Layout.
        for archivo in self.archivos_cargados:
            for fila in self.obtener_recuperados_disponibles_archivo(
                archivo
            ):
                candidatos.append(
                    {
                        "archivo": archivo,
                        "fila": fila,
                        "recuperado": True
                    }
                )

        # 2) Folios normales, respetando el orden del archivo maestro.
        for archivo in self.archivos_cargados:
            for fila in self.obtener_disponibles_archivo(
                archivo,
                incluir_errores=False
            ):
                candidatos.append(
                    {
                        "archivo": archivo,
                        "fila": fila,
                        "recuperado": False
                    }
                )

        return candidatos[:cantidad]

    # ------------------------------------------------
    # CONSULTAS DE CONTROL Y ERRORES
    # ------------------------------------------------
    # CONSULTAS DE CONTROL Y ERRORES
    # ------------------------------------------------

    def obtener_asignaciones_archivo(self, archivo_id):
        conexion = conectar_bd()
        cursor = conexion.cursor()

        cursor.execute("""
            SELECT
                fu.fila_excel,
                e.id,
                e.entregado_a,
                e.tipo_entrega,
                e.fecha,
                e.archivo_generado
            FROM folios_usados fu
            INNER JOIN entregas e
                ON e.id = fu.entrega_id
            WHERE fu.archivo_id = ?
        """, (archivo_id,))

        asignaciones = {}

        for (
            fila_excel,
            entrega_id,
            entregado_a,
            tipo_entrega,
            fecha,
            archivo_generado
        ) in cursor.fetchall():
            asignaciones[fila_excel] = {
                "entrega_id": entrega_id,
                "entregado_a": entregado_a or "",
                "tipo_entrega": tipo_entrega or "",
                "fecha": fecha or "",
                "archivo_generado": archivo_generado or "",
            }

        conexion.close()
        return asignaciones

    def obtener_errores_archivo(self, archivo_id):
        conexion = conectar_bd()
        cursor = conexion.cursor()

        cursor.execute("""
            SELECT fila_excel
            FROM folios_error
            WHERE archivo_id = ?
        """, (archivo_id,))

        errores = {
            fila[0]
            for fila in cursor.fetchall()
        }

        conexion.close()
        return errores

    def exportar_control_asignaciones(self):
        carpeta_predeterminada = (
            os.path.dirname(
                self.archivos_cargados[0]["ruta"]
            )
            if self.archivos_cargados
            else os.path.expanduser("~/Desktop")
        )

        carpeta_salida = QFileDialog.getExistingDirectory(
            self,
            "Seleccionar carpeta para guardar el control de dispersion",
            carpeta_predeterminada
        )

        if not carpeta_salida:
            return

        try:
            archivos = descargar_control_dispersion(
                carpeta_salida
            )

            detalle = "\n".join(
                os.path.basename(ruta)
                for ruta in archivos
            )

            QMessageBox.information(
                self,
                "Control de dispersion generado",
                (
                    "El Control de dispersion se genero desde "
                    "PostgreSQL correctamente.\n\n"
                    f"Archivos generados: {len(archivos):,}\n\n"
                    f"{detalle}\n\n"
                    f"Carpeta:\n{carpeta_salida}"
                )
            )

        except Exception as error:
            QMessageBox.critical(
                self,
                "Error",
                (
                    "No fue posible generar el Control de dispersion central.\n\n"
                    f"{error}"
                )
            )

    def registrar_ver_errores(self):
        opciones = [
            "Registrar Excel de errores",
            "Ver historial de errores",
        ]

        seleccion, aceptado = QInputDialog.getItem(
            self,
            "Registrar / Ver errores",
            "Selecciona una opcion:",
            opciones,
            0,
            False
        )

        if not aceptado or not seleccion:
            return

        if seleccion == "Ver historial de errores":
            try:
                errores = obtener_errores(
                    limite=100
                )

                if not errores:
                    QMessageBox.information(
                        self,
                        "Historial de errores",
                        "Todavia no hay errores registrados en el servidor."
                    )
                    return

                lineas = []

                for item in errores:
                    fecha = str(
                        item.get(
                            "fecha_registro",
                            ""
                        )
                        or ""
                    )[:19]

                    entrega = item.get(
                        "entrega_id"
                    )

                    tipo = item.get(
                        "tipo_anterior",
                        ""
                    ) or ""

                    destino = item.get(
                        "destino_anterior",
                        ""
                    ) or ""

                    origen = ""
                    if entrega:
                        origen = (
                            f" | Entrega #{entrega} "
                            f"{tipo} - {destino}"
                        )

                    lineas.append(
                        (
                            f"{item.get('id_cons', '')} | "
                            f"{item.get('estado_actual', '')}"
                            f"{origen} | {fecha}"
                        )
                    )

                texto = "\n".join(
                    lineas
                )

                QMessageBox.information(
                    self,
                    "Historial de errores",
                    (
                        "Ultimos errores registrados en PostgreSQL:\n\n"
                        f"{texto}"
                    )
                )

            except Exception as error:
                QMessageBox.critical(
                    self,
                    "Error",
                    (
                        "No fue posible consultar el historial de errores.\n\n"
                        f"{error}"
                    )
                )

            return

        ruta_error, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Excel de errores",
            "",
            "Archivos Excel (*.xlsx *.xlsm)"
        )

        if not ruta_error:
            return

        try:
            resultado = registrar_errores_servidor(
                ruta_error
            )

            self.actualizar_contadores()
            self.actualizar_dashboard_si_abierto()

            recibidos = int(
                resultado.get(
                    "folios_recibidos",
                    0
                )
                or 0
            )

            reintegrados = int(
                resultado.get(
                    "reintegrados_para_layout",
                    0
                )
                or 0
            )

            ya_recuperados = int(
                resultado.get(
                    "ya_recuperados",
                    0
                )
                or 0
            )

            no_encontrados = int(
                resultado.get(
                    "no_encontrados",
                    0
                )
                or 0
            )

            duplicados = int(
                resultado.get(
                    "duplicados_omitidos",
                    0
                )
                or 0
            )

            recuperados_total = int(
                resultado.get(
                    "folios_recuperados_disponibles",
                    0
                )
                or 0
            )

            layout_total = int(
                resultado.get(
                    "total_disponible_layout",
                    0
                )
                or 0
            )

            QMessageBox.information(
                self,
                "Errores registrados",
                (
                    "El Excel de errores fue procesado "
                    "en el servidor central.\n\n"
                    f"Folios recibidos: {recibidos:,}\n"
                    f"Recuperados para Layout: {reintegrados:,}\n"
                    f"Ya estaban recuperados: {ya_recuperados:,}\n"
                    f"No encontrados: {no_encontrados:,}\n"
                    f"Duplicados omitidos: {duplicados:,}\n\n"
                    "Folios recuperados disponibles solo para Layout: "
                    f"{recuperados_total:,}\n"
                    f"Total disponible para Layout: {layout_total:,}\n\n"
                    "No se genero ningun Excel nuevo. "
                    "El archivo recibido quedo intacto."
                )
            )

        except Exception as error:
            self.actualizar_contadores()

            QMessageBox.critical(
                self,
                "Error",
                (
                    "No fue posible registrar "
                    "el Excel de errores en el servidor.\n\n"
                    f"{error}"
                )
            )

    def detectar_columna_destino_layout(
        self,
        hoja,
        filas_objetivo
    ):
        """
        Busca automáticamente la columna que contiene alguno de los
        ocho destinos. Si no puede decidirla con seguridad, permite
        seleccionarla manualmente.
        """
        mapa_destinos = {
            normalizar_clave(nombre): nombre
            for nombre in self.nombres_fijos
        }

        puntajes = []

        for columna in range(1, hoja.max_column + 1):
            coincidencias = 0

            for fila in filas_objetivo:
                valor = hoja.cell(
                    row=fila,
                    column=columna
                ).value

                if normalizar_clave(valor) in mapa_destinos:
                    coincidencias += 1

            puntajes.append(
                (coincidencias, columna)
            )

        if puntajes:
            mejor_puntaje = max(
                puntaje
                for puntaje, _ in puntajes
            )

            mejores = [
                columna
                for puntaje, columna in puntajes
                if puntaje == mejor_puntaje
                and puntaje > 0
            ]

            if len(mejores) == 1:
                return mejores[0]

        opciones = []

        for columna in range(1, hoja.max_column + 1):
            encabezado = hoja.cell(
                row=1,
                column=columna
            ).value

            encabezado = (
                str(encabezado).strip()
                if encabezado is not None
                else "Sin encabezado"
            )

            opciones.append(
                (
                    f"{get_column_letter(columna)} - "
                    f"{encabezado}"
                )
            )

        if not opciones:
            return None

        seleccion, aceptado = QInputDialog.getItem(
            self,
            "Columna de destino",
            (
                "Selecciona la columna del Layout que contiene "
                "Tepezala, Cosio, Calvillo, etc.:"
            ),
            opciones,
            0,
            False
        )

        if not aceptado:
            return None

        return opciones.index(seleccion) + 1

    def obtener_valores_pool_layout(
        self,
        pool
    ):
        """
        Lee del Excel maestro el valor real de ID CONS correspondiente
        a cada fila seleccionada para Layout.
        """
        valores = []
        libros_abiertos = {}

        try:
            for item in pool:
                archivo = item["archivo"]
                ruta = archivo["ruta"]

                if ruta not in libros_abiertos:
                    libro = load_workbook(
                        ruta,
                        read_only=True,
                        data_only=False
                    )
                    hoja = libro[
                        archivo["hoja"]
                    ]
                    libros_abiertos[ruta] = (
                        libro,
                        hoja
                    )

                _, hoja = libros_abiertos[ruta]

                valor = hoja.cell(
                    row=item["fila"],
                    column=archivo["columna_folio"]
                ).value

                valores.append(
                    normalizar_folio(valor)
                )

        finally:
            for libro, _ in libros_abiertos.values():
                libro.close()

        return valores

    def formatear_rango_layout(self, fecha_inicio, fecha_fin):
        """
        Convierte dos fechas al formato usado en los nombres de Layout.

        Ejemplo:
        28 de septiembre a 04 de octubre de 2026
        """
        meses = [
            "enero",
            "febrero",
            "marzo",
            "abril",
            "mayo",
            "junio",
            "julio",
            "agosto",
            "septiembre",
            "octubre",
            "noviembre",
            "diciembre",
        ]

        if fecha_inicio.year == fecha_fin.year:
            return (
                f"{fecha_inicio.day:02d} de "
                f"{meses[fecha_inicio.month - 1]} a "
                f"{fecha_fin.day:02d} de "
                f"{meses[fecha_fin.month - 1]} de "
                f"{fecha_fin.year}"
            )

        return (
            f"{fecha_inicio.day:02d} de "
            f"{meses[fecha_inicio.month - 1]} de "
            f"{fecha_inicio.year} a "
            f"{fecha_fin.day:02d} de "
            f"{meses[fecha_fin.month - 1]} de "
            f"{fecha_fin.year}"
        )

    def pedir_datos_nombre_layout(self):
        """
        Solicita únicamente el consecutivo.

        Las fechas de inicio y corte se toman directamente de los
        calendarios visibles en la interfaz cuando se selecciona Layout.

        Devuelve un prefijo como:
        44_layout 28 de septiembre a 04 de octubre de 2026
        """
        consecutivo, aceptado = QInputDialog.getInt(
            self,
            "Consecutivo del Layout",
            "Ingresa el consecutivo:",
            1,
            1,
            999999,
            1
        )

        if not aceptado:
            return None

        fecha_inicio_qt = (
            self.fecha_inicio_layout.date()
        )

        fecha_fin_qt = (
            self.fecha_corte_layout.date()
        )

        fecha_inicio = datetime(
            fecha_inicio_qt.year(),
            fecha_inicio_qt.month(),
            fecha_inicio_qt.day()
        )

        fecha_fin = datetime(
            fecha_fin_qt.year(),
            fecha_fin_qt.month(),
            fecha_fin_qt.day()
        )

        if fecha_fin < fecha_inicio:
            QMessageBox.warning(
                self,
                "Rango no válido",
                (
                    "La fecha de corte no puede ser "
                    "anterior a la fecha de inicio."
                )
            )
            return None

        rango = self.formatear_rango_layout(
            fecha_inicio,
            fecha_fin
        )

        return f"{consecutivo}_layout {rango}"

    def obtener_prefijo_layout_desde_archivo(self, ruta_layout):
        """
        Si el archivo ya se llama con el formato:
        44_layout ... COMPLETO.xlsx

        reutiliza exactamente el mismo consecutivo y rango de fechas
        para los ocho archivos divididos.
        """
        nombre_base = os.path.splitext(
            os.path.basename(ruta_layout)
        )[0]

        coincidencia = re.match(
            r"^(.+?_layout\s+.+?)\s+COMPLETO$",
            nombre_base,
            flags=re.IGNORECASE
        )

        if coincidencia:
            return coincidencia.group(1).strip()

        return self.pedir_datos_nombre_layout()

    def generar_excel_layout(self):
        if not self.radio_layout.isChecked():
            QMessageBox.warning(
                self,
                "Selecciona Layout",
                "Primero selecciona la opcion Layout."
            )
            return

        ruta_layout, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Excel Layout",
            "",
            "Archivos Excel (*.xlsx *.xlsm)"
        )

        if not ruta_layout:
            return

        prefijo_layout = self.pedir_datos_nombre_layout()

        if prefijo_layout is None:
            return

        ruta_salida = os.path.join(
            os.path.dirname(ruta_layout),
            f"{prefijo_layout} COMPLETO.xlsx"
        )

        if os.path.exists(ruta_salida):
            respuesta = QMessageBox.question(
                self,
                "Archivo existente",
                (
                    "Ya existe un archivo con este nombre:\n\n"
                    f"{os.path.basename(ruta_salida)}\n\n"
                    "¿Deseas reemplazarlo?"
                ),
                QMessageBox.Yes | QMessageBox.No
            )

            if respuesta != QMessageBox.Yes:
                return

        try:
            resultado = generar_layout_servidor(
                ruta_archivo=ruta_layout,
                prefijo=prefijo_layout,
                ruta_salida=ruta_salida,
            )

            self.actualizar_contadores()
            self.actualizar_dashboard_si_abierto()

            distribucion = resultado.get(
                "distribucion",
                {}
            ) or {}

            resumen_destinos = "\n".join(
                f"{destino}: {cantidad:,}"
                for destino, cantidad
                in distribucion.items()
            )

            QMessageBox.information(
                self,
                "Layout generado",
                (
                    "El Excel Layout fue completado correctamente "
                    "desde el servidor central.\n\n"
                    f"Registros con folio asignado: "
                    f"{int(resultado.get('cantidad', 0) or 0):,}\n"
                    f"Folios recuperados reutilizados: "
                    f"{int(resultado.get('recuperados_usados', 0) or 0):,}\n"
                    f"Folios normales utilizados: "
                    f"{int(resultado.get('normales_usados', 0) or 0):,}\n\n"
                    "Distribucion:\n"
                    f"{resumen_destinos}\n\n"
                    f"Archivo:\n{ruta_salida}"
                )
            )

        except Exception as error:
            self.actualizar_contadores()

            QMessageBox.critical(
                self,
                "Error en Layout",
                (
                    "No fue posible completar el Excel Layout "
                    "desde el servidor central.\n\n"
                    f"{error}"
                )
            )

    def dividir_excel_layout(self):
        """
        Divide un Layout completo por municipio/destino.

        IMPORTANTE:
        El destino NO se obtiene de idTarjeta.

        Se obtiene exclusivamente de la columna:
        "FOLIO TARJETA PADRE/TUTOR"

        Solo se genera un Excel para los destinos que realmente tengan
        registros. Si un destino no aparece en el archivo, no se crea
        un Excel vacío.

        Todas las columnas y valores de cada fila se conservan tal cual.
        """
        ruta_layout, _ = QFileDialog.getOpenFileName(
            self,
            "Seleccionar Layout para dividir",
            "",
            "Archivos Excel (*.xlsx)"
        )

        if not ruta_layout:
            return

        libro = None

        try:
            libro = load_workbook(
                ruta_layout,
                data_only=False
            )

            hoja = libro.active

            encabezados = [
                limpiar_texto(
                    celda.value
                )
                for celda in hoja[1]
            ]

            # Buscar exactamente la columna que indica a qué municipio
            # pertenece cada registro.
            columna_destino = None

            nombres_destino_validos = (
                "folio tarjeta padre/tutor",
                "folio tarjeta padre tutor",
                "folio_tarjeta_padre/tutor",
                "folio_tarjeta_padre_tutor",
            )

            for nombre_columna in nombres_destino_validos:
                if nombre_columna in encabezados:
                    columna_destino = (
                        encabezados.index(
                            nombre_columna
                        )
                        + 1
                    )
                    break

            if columna_destino is None:
                raise ValueError(
                    (
                        'El archivo no contiene la columna '
                        '"FOLIO TARJETA PADRE/TUTOR".\n\n'
                        "Esa columna es necesaria para saber "
                        "a qué municipio pertenece cada registro."
                    )
                )

            # ID CONS se usa solamente para evitar copiar filas vacías.
            columna_id_cons = None

            if "id cons" in encabezados:
                columna_id_cons = (
                    encabezados.index(
                        "id cons"
                    )
                    + 1
                )

            mapa_destinos = {
                normalizar_clave(
                    nombre
                ): nombre
                for nombre
                in self.nombres_fijos
            }

            filas_por_destino = {
                nombre: []
                for nombre
                in self.nombres_fijos
            }

            no_reconocidas = []

            for fila in range(
                2,
                hoja.max_row + 1
            ):
                # Si existe ID CONS, solo tomar filas que ya tengan folio.
                if columna_id_cons is not None:
                    valor_folio = hoja.cell(
                        row=fila,
                        column=columna_id_cons
                    ).value

                    if (
                        valor_folio is None
                        or str(
                            valor_folio
                        ).strip() == ""
                    ):
                        continue

                valor_destino = hoja.cell(
                    row=fila,
                    column=columna_destino
                ).value

                if (
                    valor_destino is None
                    or str(
                        valor_destino
                    ).strip() == ""
                ):
                    continue

                texto_destino = str(
                    valor_destino
                ).strip()

                destino = mapa_destinos.get(
                    normalizar_clave(
                        texto_destino
                    )
                )

                if destino is None:
                    no_reconocidas.append(
                        (
                            fila,
                            texto_destino
                        )
                    )
                    continue

                filas_por_destino[
                    destino
                ].append(
                    fila
                )

            # Quedarnos únicamente con los destinos que sí tienen filas.
            destinos_con_registros = [
                destino
                for destino
                in self.nombres_fijos
                if filas_por_destino[
                    destino
                ]
            ]

            if not destinos_con_registros:
                raise ValueError(
                    (
                        "No se encontraron registros válidos "
                        "para ninguno de los 8 destinos en la columna "
                        '"FOLIO TARJETA PADRE/TUTOR".'
                    )
                )

            carpeta_salida = QFileDialog.getExistingDirectory(
                self,
                (
                    "Seleccionar carpeta para guardar "
                    "los Excel divididos"
                ),
                os.path.dirname(
                    ruta_layout
                )
            )

            if not carpeta_salida:
                libro.close()
                return

            prefijo_layout = (
                self.obtener_prefijo_layout_desde_archivo(
                    ruta_layout
                )
            )

            if prefijo_layout is None:
                libro.close()
                return

            archivos_generados = []
            resumen = []

            # Generar SOLO los destinos que realmente aparezcan.
            for destino in destinos_con_registros:
                libro_nuevo = Workbook()

                hoja_nueva = (
                    libro_nuevo.active
                )

                hoja_nueva.title = (
                    hoja.title
                )

                # Copiar encabezados exactamente como están.
                for celda_origen in hoja[1]:
                    celda_nueva = hoja_nueva.cell(
                        row=1,
                        column=celda_origen.column
                    )

                    self.copiar_celda(
                        celda_origen,
                        celda_nueva
                    )

                # Conservar anchos de columnas.
                for letra, dimension in (
                    hoja.column_dimensions.items()
                ):
                    hoja_nueva.column_dimensions[
                        letra
                    ].width = dimension.width

                fila_destino_excel = 2

                for fila_original in filas_por_destino[
                    destino
                ]:
                    # Copiar TODA la fila tal cual.
                    for celda_origen in hoja[
                        fila_original
                    ]:
                        celda_nueva = hoja_nueva.cell(
                            row=fila_destino_excel,
                            column=celda_origen.column
                        )

                        self.copiar_celda(
                            celda_origen,
                            celda_nueva
                        )

                    altura = (
                        hoja.row_dimensions[
                            fila_original
                        ].height
                    )

                    if altura is not None:
                        hoja_nueva.row_dimensions[
                            fila_destino_excel
                        ].height = altura

                    fila_destino_excel += 1

                # Mantener filtro si el archivo original lo tenía.
                if hoja.auto_filter.ref:
                    ultima_columna = (
                        hoja.max_column
                    )

                    hoja_nueva.auto_filter.ref = (
                        f"A1:"
                        f"{get_column_letter(ultima_columna)}"
                        f"{fila_destino_excel - 1}"
                    )

                nombre_salida = (
                    f"{prefijo_layout} "
                    f"{destino.upper()}.xlsx"
                )

                ruta_salida = os.path.join(
                    carpeta_salida,
                    nombre_salida
                )

                libro_nuevo.save(
                    ruta_salida
                )

                libro_nuevo.close()

                archivos_generados.append(
                    ruta_salida
                )

                resumen.append(
                    (
                        f"{destino}: "
                        f"{len(filas_por_destino[destino]):,}"
                    )
                )

            libro.close()
            libro = None

            mensaje = (
                "El Layout se dividió correctamente.\n\n"
                f"Archivos generados: "
                f"{len(archivos_generados):,}\n\n"
                "Registros por destino:\n"
                + "\n".join(
                    resumen
                )
            )

            if no_reconocidas:
                mensaje += (
                    "\n\nValores no reconocidos: "
                    f"{len(no_reconocidas):,}"
                )

                ejemplos = [
                    (
                        f"Fila {fila}: "
                        f"{valor}"
                    )
                    for fila, valor
                    in no_reconocidas[:5]
                ]

                if ejemplos:
                    mensaje += (
                        "\n"
                        + "\n".join(
                            ejemplos
                        )
                    )

            QMessageBox.information(
                self,
                "Layout dividido",
                mensaje
            )

        except Exception as error:
            if libro is not None:
                try:
                    libro.close()
                except Exception:
                    pass

            QMessageBox.critical(
                self,
                "Error al dividir Layout",
                (
                    "No fue posible dividir "
                    "el Excel Layout.\n\n"
                    f"{error}"
                )
            )

    def generar_excel(self):
        """
        Genera una entrega ISSEA/CBC desde el servidor central.

        Flujo:
        1. Valida tipo, destino y cantidad.
        2. Pide al usuario la ruta de guardado.
        3. FastAPI bloquea y asigna los folios en PostgreSQL.
        4. FastAPI genera el Excel.
        5. La app guarda el archivo recibido.
        6. Se actualizan los contadores centrales.

        Esta función ya NO registra folios ISSEA/CBC en SQLite.
        """

        # ------------------------------------------------
        # COMPROBAR SERVIDOR
        # ------------------------------------------------

        try:
            resumen = obtener_resumen()

        except Exception as error:
            QMessageBox.critical(
                self,
                "Servidor no disponible",
                (
                    "No fue posible conectar con el "
                    "servidor central.\n\n"
                    f"{error}"
                )
            )
            return

        disponibles = int(
            resumen.get(
                "folios_disponibles",
                0
            )
            or 0
        )

        if disponibles <= 0:
            QMessageBox.warning(
                self,
                "Sin folios disponibles",
                (
                    "El servidor no tiene folios "
                    "disponibles para ISSEA/CBC."
                )
            )
            self.actualizar_contadores()
            return

        # ------------------------------------------------
        # TIPO
        # ------------------------------------------------

        boton_tipo = (
            self.grupo_tipo.checkedButton()
        )

        if boton_tipo is None:
            QMessageBox.warning(
                self,
                "Dato requerido",
                (
                    "Debes seleccionar una opción: "
                    "ISSEA o CBC."
                )
            )
            return

        tipo_entrega = (
            boton_tipo.text().strip()
        )

        if tipo_entrega == "Layout":
            QMessageBox.information(
                self,
                "Layout pendiente de migración",
                (
                    "La generación de Layout se encuentra "
                    "temporalmente bloqueada mientras "
                    "migramos su control de folios y errores "
                    "a PostgreSQL.\n\n"
                    "ISSEA y CBC ya funcionan desde "
                    "el servidor central."
                )
            )
            return

        if tipo_entrega not in (
            "ISSEA",
            "CBC",
        ):
            QMessageBox.warning(
                self,
                "Tipo no válido",
                "Selecciona ISSEA o CBC."
            )
            return

        # ------------------------------------------------
        # DESTINO
        # ------------------------------------------------

        entregado_a = (
            self.combo_entregado
            .currentText()
            .strip()
        )

        if entregado_a == "":
            QMessageBox.warning(
                self,
                "Dato requerido",
                (
                    "Debes seleccionar el destino "
                    "de la entrega."
                )
            )
            return

        # ------------------------------------------------
        # CANTIDAD
        # ------------------------------------------------

        cantidad = (
            self.spin_cantidad.value()
        )

        if cantidad <= 0:
            QMessageBox.warning(
                self,
                "Cantidad no válida",
                (
                    "La cantidad debe ser mayor "
                    "que cero."
                )
            )
            return

        if cantidad > disponibles:
            QMessageBox.warning(
                self,
                "Folios insuficientes",
                (
                    f"Solicitaste {cantidad:,} folios.\n\n"
                    f"El servidor tiene "
                    f"{disponibles:,} disponibles."
                )
            )
            return

        # ------------------------------------------------
        # NOMBRE Y RUTA DE SALIDA
        # ------------------------------------------------

        fecha = datetime.now().strftime(
            "%d%m%y"
        )

        persona_archivo = nombre_seguro(
            entregado_a
        )

        tipo_archivo = nombre_seguro(
            tipo_entrega
        )

        nombre = (
            f"{fecha}_"
            f"{tipo_archivo}_"
            f"{persona_archivo}.xlsx"
        )

        # Si esta computadora tiene un Excel local activo,
        # usar su carpeta como ubicación predeterminada.
        # Si no, usar Escritorio/Home para permitir que una
        # segunda PC genere sin tener el maestro físicamente.
        if self.archivos_cargados:
            carpeta_predeterminada = os.path.dirname(
                self.archivos_cargados[0][
                    "ruta"
                ]
            )
        else:
            escritorio = os.path.join(
                os.path.expanduser("~"),
                "Desktop"
            )

            if os.path.isdir(
                escritorio
            ):
                carpeta_predeterminada = (
                    escritorio
                )
            else:
                carpeta_predeterminada = (
                    os.path.expanduser("~")
                )

        ruta_predeterminada = os.path.join(
            carpeta_predeterminada,
            nombre
        )

        ruta_salida, _ = QFileDialog.getSaveFileName(
            self,
            "Guardar folios",
            ruta_predeterminada,
            "Archivos Excel (*.xlsx)"
        )

        # IMPORTANTE:
        # La solicitud al servidor se hace DESPUÉS de elegir
        # la ruta. Si el usuario cancela, no se consume folio.
        if not ruta_salida:
            return

        if not ruta_salida.lower().endswith(
            ".xlsx"
        ):
            ruta_salida += ".xlsx"

        # ------------------------------------------------
        # GENERAR EN EL SERVIDOR
        # ------------------------------------------------

        try:
            resultado = generar_excel_servidor(
                tipo=tipo_entrega,
                destino=entregado_a,
                cantidad=cantidad,
                ruta_salida=ruta_salida,
            )

            # Actualizar inmediatamente desde PostgreSQL.
            self.actualizar_contadores()

            # Restablecer controles.
            self.input_entregado.clear()
            self.combo_entregado.setCurrentIndex(
                0
            )

            self.grupo_tipo.setExclusive(
                False
            )
            self.radio_issea.setChecked(
                False
            )
            self.radio_cbc.setChecked(
                False
            )
            self.radio_layout.setChecked(
                False
            )
            self.grupo_tipo.setExclusive(
                True
            )

            self.actualizar_campo_nombre()

            entrega_id = resultado.get(
                "entrega_id",
                ""
            )

            restantes = resultado.get(
                "folios_disponibles",
                ""
            )

            texto_restantes = ""

            if str(restantes).strip():
                try:
                    texto_restantes = (
                        "\nFolios disponibles ahora: "
                        f"{int(restantes):,}"
                    )
                except Exception:
                    texto_restantes = (
                        "\nFolios disponibles ahora: "
                        f"{restantes}"
                    )

            texto_entrega = ""

            if str(entrega_id).strip():
                texto_entrega = (
                    f"\nEntrega central: #{entrega_id}"
                )

            QMessageBox.information(
                self,
                "Entrega generada",
                (
                    "Excel generado correctamente "
                    "desde el servidor central.\n\n"
                    f"Total: {cantidad:,} folios\n"
                    f"Tipo: {tipo_entrega}\n"
                    f"Destino: {entregado_a}"
                    f"{texto_entrega}"
                    f"{texto_restantes}\n\n"
                    "Archivo guardado en:\n"
                    f"{ruta_salida}"
                )
            )

        except Exception as error:
            # Volver a consultar PostgreSQL incluso tras un
            # error, por si el servidor alcanzó a completar
            # alguna operación antes de perderse la conexión.
            self.actualizar_contadores()

            QMessageBox.critical(
                self,
                "Error",
                (
                    "No se pudo generar la entrega "
                    "desde el servidor.\n\n"
                    f"{error}"
                )
            )


if __name__ == "__main__":

    crear_base_datos()

    app = QApplication(
        sys.argv
    )

    ventana = GestorFolios()

    ventana.show()

    sys.exit(
        app.exec()
    )