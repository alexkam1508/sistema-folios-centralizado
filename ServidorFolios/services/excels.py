import hashlib
import os
from io import BytesIO

from openpyxl import load_workbook
from sqlalchemy import select
from sqlalchemy.orm import Session

from models import Folio, Lote


BASE_DIR = os.path.dirname(
    os.path.dirname(os.path.abspath(__file__))
)

UPLOADS_DIR = os.path.join(
    BASE_DIR,
    "uploads"
)

os.makedirs(
    UPLOADS_DIR,
    exist_ok=True
)


def _normalizar_id_cons(valor):
    if valor is None:
        return None

    if isinstance(valor, float) and valor.is_integer():
        texto = str(int(valor))
    else:
        texto = str(valor).strip()

    return texto if texto else None


def obtener_ruta_maestro(
    hash_archivo: str,
    nombre_archivo: str,
):
    extension = os.path.splitext(
        nombre_archivo
    )[1].lower()

    if extension not in (".xlsx", ".xlsm"):
        extension = ".xlsx"

    return os.path.join(
        UPLOADS_DIR,
        f"{hash_archivo}{extension}"
    )


def guardar_copia_maestro(
    contenido: bytes,
    hash_archivo: str,
    nombre_archivo: str,
):
    ruta = obtener_ruta_maestro(
        hash_archivo,
        nombre_archivo,
    )

    with open(ruta, "wb") as archivo:
        archivo.write(contenido)

    return ruta


def cargar_excel_master(
    db: Session,
    nombre_archivo: str,
    contenido: bytes,
):
    hash_archivo = hashlib.sha256(
        contenido
    ).hexdigest()

    # Guardar siempre una copia del Excel original
    # en el servidor.
    ruta_guardada = guardar_copia_maestro(
        contenido,
        hash_archivo,
        nombre_archivo,
    )

    lote_existente = db.scalar(
        select(Lote).where(
            Lote.hash_archivo == hash_archivo
        )
    )

    # Si ya existía, NO duplicamos los folios.
    # Solamente garantizamos que el servidor
    # conserve una copia del Excel maestro.
    if lote_existente:
        return {
            "mensaje": (
                "El lote ya estaba registrado. "
                "Se conservó la copia del Excel maestro."
            ),
            "lote_id": lote_existente.id,
            "archivo": lote_existente.nombre_archivo,
            "folios_cargados": 0,
            "folios_existentes": lote_existente.total_folios,
            "copia_maestro": True,
        }

    try:
        workbook = load_workbook(
            BytesIO(contenido),
            read_only=True,
            data_only=True,
        )
    except Exception as error:
        try:
            os.remove(ruta_guardada)
        except Exception:
            pass

        raise ValueError(
            f"No se pudo abrir el Excel: {error}"
        )

    hoja = workbook.active

    fila_encabezado = None
    columna_id_cons = None

    max_busqueda = min(
        hoja.max_row,
        20
    )

    for numero_fila, fila in enumerate(
        hoja.iter_rows(
            min_row=1,
            max_row=max_busqueda,
            values_only=True,
        ),
        start=1,
    ):
        for numero_columna, valor in enumerate(
            fila,
            start=1,
        ):
            if valor is None:
                continue

            encabezado = str(
                valor
            ).strip().upper()

            if encabezado == "ID CONS":
                fila_encabezado = numero_fila
                columna_id_cons = numero_columna
                break

        if columna_id_cons is not None:
            break

    if columna_id_cons is None:
        workbook.close()

        raise ValueError(
            "No se encontró la columna 'ID CONS' en el Excel."
        )

    folios = []
    folios_vistos = set()
    duplicados_archivo = set()

    for numero_fila, fila in enumerate(
        hoja.iter_rows(
            min_row=fila_encabezado + 1,
            values_only=True,
        ),
        start=fila_encabezado + 1,
    ):
        indice = columna_id_cons - 1

        if indice >= len(fila):
            continue

        id_cons = _normalizar_id_cons(
            fila[indice]
        )

        if not id_cons:
            continue

        if id_cons in folios_vistos:
            duplicados_archivo.add(
                id_cons
            )
            continue

        folios_vistos.add(
            id_cons
        )

        folios.append(
            {
                "id_cons": id_cons,
                "fila_origen": numero_fila,
            }
        )

    workbook.close()

    if not folios:
        raise ValueError(
            "El archivo no contiene folios en la columna ID CONS."
        )

    if duplicados_archivo:
        ejemplos = ", ".join(
            list(duplicados_archivo)[:10]
        )

        raise ValueError(
            "El Excel contiene ID CONS duplicados. "
            f"Ejemplos: {ejemplos}"
        )

    ids_nuevos = [
        folio["id_cons"]
        for folio in folios
    ]

    existentes = db.scalars(
        select(Folio.id_cons).where(
            Folio.id_cons.in_(
                ids_nuevos
            )
        )
    ).all()

    if existentes:
        ejemplos = ", ".join(
            existentes[:10]
        )

        raise ValueError(
            "Algunos folios ya existen en el servidor. "
            f"Ejemplos: {ejemplos}"
        )

    try:
        lote = Lote(
            nombre_archivo=nombre_archivo,
            hash_archivo=hash_archivo,
            total_folios=len(folios),
            activo=True,
        )

        db.add(lote)
        db.flush()

        registros = [
            Folio(
                lote_id=lote.id,
                id_cons=folio["id_cons"],
                fila_origen=folio["fila_origen"],
                estado="disponible",
            )
            for folio in folios
        ]

        db.add_all(
            registros
        )

        db.commit()
        db.refresh(lote)

        return {
            "mensaje": "Excel cargado correctamente",
            "lote_id": lote.id,
            "archivo": lote.nombre_archivo,
            "folios_cargados": lote.total_folios,
            "copia_maestro": True,
        }

    except Exception:
        db.rollback()
        raise