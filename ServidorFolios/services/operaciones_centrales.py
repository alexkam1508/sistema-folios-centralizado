from __future__ import annotations

from collections import defaultdict
from datetime import date, datetime
from io import BytesIO
from pathlib import Path
import hashlib
import json
import os
import re
import unicodedata
import uuid
import zipfile

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment
from sqlalchemy import text


ESTADO_DISPONIBLE = "disponible"
ESTADO_ASIGNADO = "asignado"
ESTADO_RECUPERADO = "recuperado_error"
ESTADO_INACTIVO = "inactivo"
ESTADO_INACTIVO_RECUPERADO = "inactivo_recuperado"

DESTINOS = [
    "Calvillo",
    "Cosio",
    "Pabellon de Arteaga",
    "Palomino Dena",
    "San Francisco de los Romo",
    "San Jose de Gracia",
    "Tepezala",
    "Villa Juarez (Asientos)",
]

MESES = {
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

SERVIDOR_DIR = Path(__file__).resolve().parent.parent
SALIDAS_DIR = SERVIDOR_DIR / "salidas"
SALIDAS_DIR.mkdir(parents=True, exist_ok=True)


def limpiar_texto(valor):
    if valor is None:
        return ""
    texto_valor = str(valor).strip().lower()
    texto_valor = unicodedata.normalize("NFKD", texto_valor)
    texto_valor = "".join(
        caracter
        for caracter in texto_valor
        if not unicodedata.combining(caracter)
    )
    return " ".join(texto_valor.split())


def normalizar_clave(valor):
    texto_valor = limpiar_texto(valor)
    texto_valor = texto_valor.replace("_", " ")
    texto_valor = re.sub(r"\s+", " ", texto_valor)
    return texto_valor.strip()


def normalizar_folio(valor):
    if valor is None:
        return ""
    if isinstance(valor, bool):
        return str(valor).strip()
    if isinstance(valor, int):
        return str(valor)
    if isinstance(valor, float):
        if valor.is_integer():
            return str(int(valor))
        return str(valor).strip()
    texto_valor = str(valor).strip()
    if texto_valor.endswith(".0") and texto_valor[:-2].isdigit():
        return texto_valor[:-2]
    return texto_valor


def nombre_seguro(texto):
    texto = str(texto or "").strip()
    texto = re.sub(r'[<>:"/\\|?*]', "", texto)
    texto = re.sub(r"\s+", "_", texto)
    return texto or "archivo"


def canonizar_destino(valor):
    clave = normalizar_clave(valor)
    if not clave:
        return ""
    mapa = {normalizar_clave(nombre): nombre for nombre in DESTINOS}
    if clave in mapa:
        return mapa[clave]
    for clave_oficial, nombre in mapa.items():
        if clave_oficial and clave_oficial in clave:
            return nombre
    if "villa juarez" in clave:
        return "Villa Juarez (Asientos)"
    return ""


def asegurar_tablas_centrales(db):
    db.execute(text("""
        CREATE TABLE IF NOT EXISTS entrega_metadata (
            entrega_id INTEGER PRIMARY KEY,
            archivo_generado TEXT,
            prefijo_layout TEXT,
            texto_control TEXT,
            fecha_registro TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """))

    db.execute(text("""
        CREATE TABLE IF NOT EXISTS dashboard_importados (
            folio_valor TEXT PRIMARY KEY,
            entregado_a TEXT NOT NULL,
            tipo_entrega TEXT NOT NULL,
            fecha DATE NOT NULL,
            archivo_origen TEXT,
            hash_archivo TEXT,
            fecha_importacion TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
        )
    """))

    db.execute(text("""
        CREATE TABLE IF NOT EXISTS dashboard_config (
            clave TEXT PRIMARY KEY,
            valor TEXT NOT NULL
        )
    """))


def _corte_dashboard(db):
    asegurar_tablas_centrales(db)
    fila = db.execute(text("""
        SELECT valor
        FROM dashboard_config
        WHERE clave = 'ocultar_entregas_hasta_id'
    """)).first()
    if not fila:
        return 0
    try:
        return int(fila[0])
    except Exception:
        return 0


def reactivar_lote(db, lote_id):
    fila = db.execute(
        text("SELECT activo FROM lotes WHERE id = :id"),
        {"id": lote_id},
    ).first()
    if fila is None:
        return False

    if bool(fila[0]):
        return False

    db.execute(
        text("UPDATE lotes SET activo = TRUE WHERE id = :id"),
        {"id": lote_id},
    )
    db.execute(text("""
        UPDATE folios
        SET estado = CASE
            WHEN estado = :inactivo THEN :disponible
            WHEN estado = :inactivo_recuperado THEN :recuperado
            ELSE estado
        END
        WHERE lote_id = :lote_id
    """), {
        "inactivo": ESTADO_INACTIVO,
        "disponible": ESTADO_DISPONIBLE,
        "inactivo_recuperado": ESTADO_INACTIVO_RECUPERADO,
        "recuperado": ESTADO_RECUPERADO,
        "lote_id": lote_id,
    })
    return True


def desactivar_lote(db, lote_id):
    lote = db.execute(text("""
        SELECT id, nombre_archivo, activo
        FROM lotes
        WHERE id = :id
        FOR UPDATE
    """), {"id": lote_id}).first()

    if lote is None:
        raise ValueError("El lote indicado no existe.")

    if not bool(lote[2]):
        return {
            "mensaje": "El lote ya estaba desactivado.",
            "lote_id": lote[0],
            "archivo": lote[1],
            "desactivado": False,
        }

    db.execute(
        text("UPDATE lotes SET activo = FALSE WHERE id = :id"),
        {"id": lote_id},
    )

    db.execute(text("""
        UPDATE folios
        SET estado = CASE
            WHEN estado = :disponible THEN :inactivo
            WHEN estado = :recuperado THEN :inactivo_recuperado
            ELSE estado
        END
        WHERE lote_id = :lote_id
    """), {
        "disponible": ESTADO_DISPONIBLE,
        "inactivo": ESTADO_INACTIVO,
        "recuperado": ESTADO_RECUPERADO,
        "inactivo_recuperado": ESTADO_INACTIVO_RECUPERADO,
        "lote_id": lote_id,
    })

    return {
        "mensaje": "Lote desactivado correctamente.",
        "lote_id": lote[0],
        "archivo": lote[1],
        "desactivado": True,
    }


def obtener_resumen_central(db):
    lotes = db.execute(text("""
        SELECT id, nombre_archivo, total_folios, fecha_carga
        FROM lotes
        WHERE activo = TRUE
        ORDER BY id
    """)).all()

    totales = db.execute(text("""
        SELECT
            COUNT(*) AS total,
            COUNT(*) FILTER (WHERE f.estado = :disponible) AS disponibles,
            COUNT(*) FILTER (WHERE f.estado = :asignado) AS asignados,
            COUNT(*) FILTER (WHERE f.estado = :recuperado) AS recuperados
        FROM folios f
        INNER JOIN lotes l ON l.id = f.lote_id
        WHERE l.activo = TRUE
    """), {
        "disponible": ESTADO_DISPONIBLE,
        "asignado": ESTADO_ASIGNADO,
        "recuperado": ESTADO_RECUPERADO,
    }).first()

    total = int(totales[0] or 0)
    disponibles = int(totales[1] or 0)
    asignados = int(totales[2] or 0)
    recuperados = int(totales[3] or 0)

    detalle = []
    for lote in lotes:
        datos = db.execute(text("""
            SELECT
                COUNT(*) AS total,
                COUNT(*) FILTER (WHERE estado = :disponible) AS disponibles,
                COUNT(*) FILTER (WHERE estado = :asignado) AS asignados,
                COUNT(*) FILTER (WHERE estado = :recuperado) AS recuperados
            FROM folios
            WHERE lote_id = :lote_id
        """), {
            "lote_id": lote[0],
            "disponible": ESTADO_DISPONIBLE,
            "asignado": ESTADO_ASIGNADO,
            "recuperado": ESTADO_RECUPERADO,
        }).first()

        detalle.append({
            "id": lote[0],
            "archivo": lote[1],
            "total": int(datos[0] or 0),
            "disponibles": int(datos[1] or 0),
            "asignados": int(datos[2] or 0),
            "recuperados": int(datos[3] or 0),
            "layout_disponibles": int((datos[1] or 0) + (datos[3] or 0)),
            "activo": True,
            "fecha_carga": lote[3],
        })

    return {
        "servidor": "activo",
        "base_datos": "conectada",
        "total_folios": total,
        "folios_asignados": asignados,
        "folios_disponibles": disponibles,
        "folios_recuperados_error": recuperados,
        "folios_disponibles_layout": disponibles + recuperados,
        "cantidad_lotes": len(detalle),
        "lotes_activos": detalle,
    }


def _filas_reales_layout(hoja):
    max_col_original = hoja.max_column
    claves = {
        "idtarjeta", "ppnombre", "genero", "fechanacimiento",
        "curp", "ppcurp", "rfc", "telefonofijo", "telefonocelular",
        "correo", "codigopostal", "colonia", "calle", "numero",
        "escolaridad", "estadocivil",
    }
    columnas_clave = []
    for columna in range(1, hoja.max_column + 1):
        encabezado = limpiar_texto(hoja.cell(1, columna).value)
        encabezado = re.sub(r"[\s_]+", "", encabezado)
        if encabezado in claves:
            columnas_clave.append(columna)

    filas = []
    for numero in range(2, hoja.max_row + 1):
        columnas = columnas_clave or range(1, max_col_original + 1)
        if any(hoja.cell(numero, col).value not in (None, "") for col in columnas):
            filas.append(numero)
    return filas


def _detectar_columna_destino(hoja, filas_objetivo):
    mapa = {normalizar_clave(nombre): nombre for nombre in DESTINOS}
    candidatos_encabezado = {
        "folio tarjeta padre/tutor",
        "folio tarjeta padre tutor",
        "folio_tarjeta_padre/tutor",
        "folio_tarjeta_padre_tutor",
    }

    for columna in range(1, hoja.max_column + 1):
        encabezado = limpiar_texto(hoja.cell(1, columna).value)
        if encabezado in candidatos_encabezado:
            return columna

    puntajes = []
    for columna in range(1, hoja.max_column + 1):
        coincidencias = 0
        for fila in filas_objetivo:
            if normalizar_clave(hoja.cell(fila, columna).value) in mapa:
                coincidencias += 1
        puntajes.append((coincidencias, columna))

    mejor = max((p for p, _ in puntajes), default=0)
    mejores = [c for p, c in puntajes if p == mejor and p > 0]
    if len(mejores) == 1:
        return mejores[0]

    raise ValueError(
        'No fue posible identificar con seguridad la columna de destino del Layout. '
        'Verifica que contenga valores como Calvillo, Cosio, Tepezala, etc.'
    )


def _texto_control_layout(prefijo):
    texto = normalizar_clave(prefijo)
    coincidencia = re.search(
        r"layout\s+(\d{1,2})\s+de\s+([a-z]+)\s+a\s+"
        r"(\d{1,2})\s+de\s+([a-z]+)\s+de\s+(\d{4})",
        texto,
    )
    if coincidencia:
        return (
            f"layout {int(coincidencia.group(1)):02d} {coincidencia.group(2)} "
            f"al {int(coincidencia.group(3)):02d} {coincidencia.group(4)} "
            f"{coincidencia.group(5)}"
        )
    coincidencia = re.search(
        r"layout\s+(\d{1,2})\s+de\s+([a-z]+)\s+de\s+(\d{4})\s+a\s+"
        r"(\d{1,2})\s+de\s+([a-z]+)\s+de\s+(\d{4})",
        texto,
    )
    if coincidencia:
        return (
            f"layout {int(coincidencia.group(1)):02d} {coincidencia.group(2)} {coincidencia.group(3)} "
            f"al {int(coincidencia.group(4)):02d} {coincidencia.group(5)} {coincidencia.group(6)}"
        )
    return "Layout"


def generar_layout_central(db, nombre_archivo, contenido, prefijo):
    asegurar_tablas_centrales(db)

    try:
        libro = load_workbook(BytesIO(contenido), data_only=False)
    except Exception as error:
        raise ValueError(f"No fue posible leer el Excel Layout: {error}") from error

    ruta_salida = None
    try:
        hoja = libro.active
        filas_reales = _filas_reales_layout(hoja)
        if not filas_reales:
            raise ValueError("El Excel Layout no contiene registros para procesar.")

        encabezados = [limpiar_texto(hoja.cell(1, c).value) for c in range(1, hoja.max_column + 1)]
        if "id cons" in encabezados:
            col_id = encabezados.index("id cons") + 1
        else:
            col_id = hoja.max_column + 1
            hoja.cell(1, col_id, "ID CONS")

        filas_objetivo = [
            fila for fila in filas_reales
            if not normalizar_folio(hoja.cell(fila, col_id).value)
        ]
        if not filas_objetivo:
            raise ValueError("El Layout seleccionado ya tiene ID CONS en todos sus registros.")

        col_destino = _detectar_columna_destino(hoja, filas_objetivo)
        destinos_fila = {}
        invalidas = []
        for fila in filas_objetivo:
            valor = hoja.cell(fila, col_destino).value
            destino = canonizar_destino(valor)
            if not destino:
                invalidas.append((fila, "" if valor is None else str(valor)))
            else:
                destinos_fila[fila] = destino

        if invalidas:
            detalle = "\n".join(f"Fila {fila}: {valor}" for fila, valor in invalidas[:10])
            extra = f"\n... y {len(invalidas)-10} fila(s) más." if len(invalidas) > 10 else ""
            raise ValueError(
                "Hay registros cuyo destino no coincide con ninguna de las 8 opciones.\n\n"
                f"{detalle}{extra}"
            )

        cantidad = len(filas_objetivo)
        recuperados = db.execute(text("""
            SELECT f.id, f.id_cons
            FROM folios f
            INNER JOIN lotes l ON l.id = f.lote_id
            WHERE l.activo = TRUE
              AND f.estado = :estado
            ORDER BY f.id
            LIMIT :cantidad
            FOR UPDATE SKIP LOCKED
        """), {"estado": ESTADO_RECUPERADO, "cantidad": cantidad}).all()

        faltan = cantidad - len(recuperados)
        normales = []
        if faltan > 0:
            normales = db.execute(text("""
                SELECT f.id, f.id_cons
                FROM folios f
                INNER JOIN lotes l ON l.id = f.lote_id
                WHERE l.activo = TRUE
                  AND f.estado = :estado
                ORDER BY f.id
                LIMIT :cantidad
                FOR UPDATE SKIP LOCKED
            """), {"estado": ESTADO_DISPONIBLE, "cantidad": faltan}).all()

        pool = list(recuperados) + list(normales)
        if len(pool) != cantidad:
            raise ValueError(
                f"El Layout necesita {cantidad:,} folios y el servidor solo pudo reservar {len(pool):,}."
            )

        asignaciones = []
        for fila_layout, folio in zip(filas_objetivo, pool):
            destino = destinos_fila[fila_layout]
            hoja.cell(fila_layout, col_id, folio[1])
            asignaciones.append({
                "fila": fila_layout,
                "folio_id": folio[0],
                "id_cons": folio[1],
                "destino": destino,
                "recuperado": folio in recuperados,
            })

        nombre_salida = f"{prefijo.strip()} COMPLETO.xlsx"
        ruta_salida = SALIDAS_DIR / f"layout_{uuid.uuid4().hex}_{nombre_seguro(nombre_salida)}"
        libro.save(ruta_salida)
        libro.close()
        libro = None

        por_destino = defaultdict(list)
        for item in asignaciones:
            por_destino[item["destino"]].append(item)

        texto_control = _texto_control_layout(prefijo)
        entregas = []
        for destino in DESTINOS:
            items = por_destino.get(destino, [])
            if not items:
                continue

            entrega_id = db.execute(text("""
                INSERT INTO entregas (tipo, destino, cantidad, fecha)
                VALUES ('Layout', :destino, :cantidad, CURRENT_TIMESTAMP)
                RETURNING id
            """), {"destino": destino, "cantidad": len(items)}).scalar_one()

            for item in items:
                db.execute(text("""
                    INSERT INTO entrega_folios (entrega_id, folio_id)
                    VALUES (:entrega_id, :folio_id)
                """), {"entrega_id": entrega_id, "folio_id": item["folio_id"]})
                db.execute(text("""
                    UPDATE folios
                    SET estado = :asignado
                    WHERE id = :folio_id
                """), {"asignado": ESTADO_ASIGNADO, "folio_id": item["folio_id"]})

            db.execute(text("""
                INSERT INTO entrega_metadata (
                    entrega_id, archivo_generado, prefijo_layout, texto_control
                ) VALUES (
                    :entrega_id, :archivo, :prefijo, :texto_control
                )
                ON CONFLICT (entrega_id)
                DO UPDATE SET
                    archivo_generado = EXCLUDED.archivo_generado,
                    prefijo_layout = EXCLUDED.prefijo_layout,
                    texto_control = EXCLUDED.texto_control
            """), {
                "entrega_id": entrega_id,
                "archivo": nombre_salida,
                "prefijo": prefijo,
                "texto_control": texto_control,
            })
            entregas.append(entrega_id)

        recuperados_usados = len(recuperados)
        normales_usados = len(normales)
        distribucion = {destino: len(por_destino.get(destino, [])) for destino in DESTINOS if por_destino.get(destino)}

        return {
            "ruta": str(ruta_salida),
            "nombre": nombre_salida,
            "cantidad": cantidad,
            "recuperados_usados": recuperados_usados,
            "normales_usados": normales_usados,
            "distribucion": distribucion,
            "entregas": entregas,
        }

    except Exception:
        if libro is not None:
            try:
                libro.close()
            except Exception:
                pass
        if ruta_salida and Path(ruta_salida).exists():
            try:
                Path(ruta_salida).unlink()
            except Exception:
                pass
        raise


def generar_control_dispersion_zip(db):
    asegurar_tablas_centrales(db)

    filas = db.execute(text("""
        SELECT
            l.id AS lote_id,
            l.nombre_archivo,
            f.id_cons,
            e.tipo,
            e.destino,
            e.fecha,
            em.texto_control
        FROM entrega_folios ef
        INNER JOIN folios f ON f.id = ef.folio_id
        INNER JOIN lotes l ON l.id = f.lote_id
        INNER JOIN entregas e ON e.id = ef.entrega_id
        LEFT JOIN entrega_metadata em ON em.entrega_id = e.id
        WHERE l.activo = TRUE
        ORDER BY l.id, f.id
    """)).all()

    if not filas:
        raise ValueError("Todavía no hay folios asignados en los lotes activos.")

    por_lote = defaultdict(list)
    nombres_lote = {}
    for fila in filas:
        por_lote[fila[0]].append(fila)
        nombres_lote[fila[0]] = fila[1]

    fecha_exportacion = datetime.now().strftime("%Y-%m-%d")
    zip_path = SALIDAS_DIR / f"control_dispersion_{uuid.uuid4().hex}.zip"
    nombres_generados = []

    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for lote_id, datos in por_lote.items():
            libro = Workbook()
            hoja = libro.active
            hoja.title = "Dispersion"
            hoja.append(["ID CONS", "idTarjeta", "PP_Nombre"])
            hoja["B1"].alignment = Alignment(horizontal="center", vertical="center")
            hoja.column_dimensions["A"].width = 16
            hoja.column_dimensions["B"].width = 45
            hoja.column_dimensions["C"].width = 18

            for _, _, id_cons, tipo, destino, fecha, texto_control in datos:
                tipo = str(tipo or "").strip()
                destino = str(destino or "").strip()
                if tipo.lower() == "layout":
                    id_tarjeta = texto_control or (f"Layout - {destino.upper()}" if destino else "Layout")
                    pp_nombre = ""
                else:
                    id_tarjeta = f"{tipo.upper()} - {destino.upper()}".strip(" -")
                    try:
                        pp_nombre = fecha.strftime("%d/%m/%Y")
                    except Exception:
                        pp_nombre = str(fecha or "")[:10]

                hoja.append([id_cons, id_tarjeta, pp_nombre])
                hoja.cell(hoja.max_row, 2).alignment = Alignment(horizontal="center", vertical="center")

            hoja.freeze_panes = "A2"
            hoja.auto_filter.ref = f"A1:C{hoja.max_row}"

            base_nombre = os.path.splitext(nombres_lote[lote_id])[0]
            nombre = f"{fecha_exportacion}_CONTROL_DISPERSION_{nombre_seguro(base_nombre)}.xlsx"
            memoria = BytesIO()
            libro.save(memoria)
            libro.close()
            zf.writestr(nombre, memoria.getvalue())
            nombres_generados.append(nombre)

    return str(zip_path), nombres_generados


def _encontrar_columna(encabezados, candidatos):
    candidatos_norm = {re.sub(r"[\s_]+", "", limpiar_texto(x)) for x in candidatos}
    for indice, encabezado in enumerate(encabezados):
        if re.sub(r"[\s_]+", "", limpiar_texto(encabezado)) in candidatos_norm:
            return indice
    return None


def _parsear_fecha(valor):
    if isinstance(valor, datetime):
        return valor.date()
    if isinstance(valor, date):
        return valor
    texto_valor = str(valor or "").strip()
    if not texto_valor:
        return None
    for formato in ("%d/%m/%Y", "%d-%m-%Y", "%Y-%m-%d", "%d/%m/%y", "%d-%m-%y"):
        try:
            return datetime.strptime(texto_valor, formato).date()
        except ValueError:
            pass
    match = re.fullmatch(r"(\d{1,2})[-/\s]([A-Za-zÁÉÍÓÚáéíóúÑñ]+)[-/\s](\d{2,4})", texto_valor)
    if match:
        mes = MESES.get(normalizar_clave(match.group(2)))
        anio = int(match.group(3))
        if anio < 100:
            anio += 2000
        if mes:
            try:
                return date(anio, mes, int(match.group(1)))
            except ValueError:
                pass
    return None


def _fecha_desde_nombre(nombre_archivo):
    base = os.path.splitext(os.path.basename(nombre_archivo))[0]
    match = re.match(r"^(\d{2})(\d{2})(\d{2})(?:_|-)", base)
    if match:
        try:
            return date(2000 + int(match.group(3)), int(match.group(2)), int(match.group(1)))
        except ValueError:
            pass
    normal = normalizar_clave(base)
    match = re.search(r"a\s+(\d{1,2})\s+de\s+([a-z]+)\s+de\s+(\d{4})", normal)
    if match:
        mes = MESES.get(match.group(2))
        if mes:
            try:
                return date(int(match.group(3)), mes, int(match.group(1)))
            except ValueError:
                pass
    return None


def _inferir_tipo_destino(valor_id_tarjeta, nombre_archivo):
    texto_valor = str(valor_id_tarjeta or "").strip().replace("–", "-").replace("—", "-")
    tipo = ""
    destino = ""
    match = re.match(r"^\s*(ISSEA|CBC|LAYOUT)\s*[-:]\s*(.+?)\s*$", texto_valor, flags=re.I)
    if match:
        tipo_raw = match.group(1).upper()
        tipo = "Layout" if tipo_raw == "LAYOUT" else tipo_raw
        destino = match.group(2).strip()
    else:
        nombre_norm = normalizar_clave(nombre_archivo)
        if "issea" in nombre_norm:
            tipo = "ISSEA"
        elif "cbc" in nombre_norm:
            tipo = "CBC"
        elif "layout" in nombre_norm:
            tipo = "Layout"
        destino = texto_valor

    destino_canonico = canonizar_destino(destino)
    return tipo, destino_canonico


def importar_historico_excel(db, nombre_archivo, contenido):
    asegurar_tablas_centrales(db)
    try:
        libro = load_workbook(BytesIO(contenido), read_only=True, data_only=False)
    except Exception as error:
        raise ValueError(f"No fue posible leer el Excel histórico: {error}") from error

    try:
        hoja = libro.active
        encabezados = [c.value for c in hoja[1]]
        col_folio = _encontrar_columna(encabezados, ("ID CONS", "ID_CONS", "IDCONS"))
        col_tarjeta = _encontrar_columna(encabezados, ("idTarjeta", "id Tarjeta", "id_tarjeta"))
        col_pp = _encontrar_columna(encabezados, ("PP_Nombre", "PP Nombre", "PPNombre"))
        if col_folio is None or col_tarjeta is None:
            raise ValueError("El histórico debe contener ID CONS e idTarjeta.")

        hash_archivo = hashlib.sha256(contenido).hexdigest()
        importadas = 0
        omitidas = 0
        fecha_nombre = _fecha_desde_nombre(nombre_archivo)

        for fila in hoja.iter_rows(min_row=2, values_only=True):
            if col_folio >= len(fila) or col_tarjeta >= len(fila):
                continue
            folio = normalizar_folio(fila[col_folio])
            tarjeta = fila[col_tarjeta]
            if not folio or tarjeta in (None, ""):
                omitidas += 1
                continue
            tipo, destino = _inferir_tipo_destino(tarjeta, nombre_archivo)
            if tipo not in ("ISSEA", "CBC", "Layout") or not destino:
                omitidas += 1
                continue
            fecha = None
            if col_pp is not None and col_pp < len(fila):
                fecha = _parsear_fecha(fila[col_pp])
            fecha = fecha or fecha_nombre or datetime.now().date()

            db.execute(text("""
                INSERT INTO dashboard_importados (
                    folio_valor, entregado_a, tipo_entrega, fecha,
                    archivo_origen, hash_archivo
                ) VALUES (
                    :folio, :destino, :tipo, :fecha, :archivo, :hash
                )
                ON CONFLICT (folio_valor)
                DO UPDATE SET
                    entregado_a = EXCLUDED.entregado_a,
                    tipo_entrega = EXCLUDED.tipo_entrega,
                    fecha = EXCLUDED.fecha,
                    archivo_origen = EXCLUDED.archivo_origen,
                    hash_archivo = EXCLUDED.hash_archivo
            """), {
                "folio": folio,
                "destino": destino,
                "tipo": tipo,
                "fecha": fecha,
                "archivo": nombre_archivo,
                "hash": hash_archivo,
            })
            importadas += 1

        return {
            "archivo": nombre_archivo,
            "filas_importadas": importadas,
            "filas_omitidas": omitidas,
        }
    finally:
        libro.close()


def dashboard_anios(db):
    asegurar_tablas_centrales(db)
    corte = _corte_dashboard(db)
    filas = db.execute(text("""
        SELECT DISTINCT EXTRACT(YEAR FROM fecha)::INTEGER AS anio
        FROM entregas
        WHERE id > :corte
          AND fecha IS NOT NULL
        UNION
        SELECT DISTINCT EXTRACT(YEAR FROM fecha)::INTEGER AS anio
        FROM dashboard_importados
        WHERE fecha IS NOT NULL
        ORDER BY anio DESC
    """), {"corte": corte}).all()
    return [str(int(f[0])) for f in filas if f[0] is not None]


def dashboard_datos(db, anio="", mes="", tipo="", destino=""):
    asegurar_tablas_centrales(db)
    corte = _corte_dashboard(db)

    app_rows = db.execute(text("""
        SELECT e.destino, e.tipo, e.fecha, COUNT(*) AS total
        FROM entrega_folios ef
        INNER JOIN entregas e ON e.id = ef.entrega_id
        WHERE e.id > :corte
        GROUP BY e.destino, e.tipo, e.fecha
    """), {"corte": corte}).all()

    hist_rows = db.execute(text("""
        SELECT entregado_a, tipo_entrega, fecha, COUNT(*) AS total
        FROM dashboard_importados
        GROUP BY entregado_a, tipo_entrega, fecha
    """)).all()

    def coincide(fecha_valor, tipo_valor, destino_valor):
        if fecha_valor:
            try:
                fy = str(fecha_valor.year)
                fm = f"{fecha_valor.month:02d}"
            except Exception:
                texto_fecha = str(fecha_valor)[:10]
                partes = texto_fecha.split("-")
                fy = partes[0] if partes else ""
                fm = partes[1] if len(partes) > 1 else ""
        else:
            fy = fm = ""
        if anio and fy != str(anio):
            return False
        if mes and fm != str(mes).zfill(2):
            return False
        if tipo and str(tipo_valor or "") != str(tipo):
            return False
        if destino and normalizar_clave(destino_valor) != normalizar_clave(destino):
            return False
        return True

    cantidades_destino = {nombre: 0 for nombre in DESTINOS}
    extras = defaultdict(int)
    cantidades_tipo = {"ISSEA": 0, "CBC": 0, "Layout": 0}
    total_periodo = 0

    for entregado_a, tipo_entrega, fecha_valor, cantidad in list(app_rows) + list(hist_rows):
        if not coincide(fecha_valor, tipo_entrega, entregado_a):
            continue
        cantidad = int(cantidad or 0)
        total_periodo += cantidad
        canonico = canonizar_destino(entregado_a)
        if canonico:
            cantidades_destino[canonico] += cantidad
        else:
            extras[str(entregado_a or "Sin destino")] += cantidad
        clave_tipo = str(tipo_entrega or "Sin tipo")
        cantidades_tipo[clave_tipo] = cantidades_tipo.get(clave_tipo, 0) + cantidad

    destinos = [(n, c) for n, c in cantidades_destino.items() if c > 0]
    destinos.extend((n, c) for n, c in extras.items() if c > 0)
    tipos = [(n, c) for n, c in cantidades_tipo.items() if c > 0]
    destinos.sort(key=lambda x: x[1], reverse=True)
    tipos.sort(key=lambda x: x[1], reverse=True)

    total_app = db.execute(text("""
        SELECT COUNT(*)
        FROM entrega_folios ef
        INNER JOIN entregas e ON e.id = ef.entrega_id
        WHERE e.id > :corte
    """), {"corte": corte}).scalar() or 0

    total_historicos = db.execute(text("SELECT COUNT(*) FROM dashboard_importados")).scalar() or 0
    resumen = obtener_resumen_central(db)

    return {
        "total_periodo": int(total_periodo),
        "total_asignados_app": int(total_app),
        "total_historicos": int(total_historicos),
        "total_cargados_actuales": int(resumen["total_folios"]),
        "libres_actuales": int(resumen["folios_disponibles_layout"]),
        "destinos": [{"nombre": n, "cantidad": c} for n, c in destinos],
        "tipos": [{"nombre": n, "cantidad": c} for n, c in tipos],
    }


def borrar_dashboard(db):
    asegurar_tablas_centrales(db)
    max_id = db.execute(text("SELECT COALESCE(MAX(id), 0) FROM entregas")).scalar() or 0
    db.execute(text("DELETE FROM dashboard_importados"))
    db.execute(text("""
        INSERT INTO dashboard_config (clave, valor)
        VALUES ('ocultar_entregas_hasta_id', :valor)
        ON CONFLICT (clave)
        DO UPDATE SET valor = EXCLUDED.valor
    """), {"valor": str(int(max_id))})
    return {
        "mensaje": "Dashboard limpiado correctamente.",
        "entregas_ocultas_hasta_id": int(max_id),
    }
