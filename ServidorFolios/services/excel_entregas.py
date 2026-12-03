import os
import re
import unicodedata
from copy import copy

from openpyxl import Workbook, load_workbook
from sqlalchemy import select
from sqlalchemy.orm import Session

from models import Entrega, EntregaFolio, Folio, Lote
from services.excels import obtener_ruta_maestro


BASE_DIR = os.path.dirname(
    os.path.dirname(os.path.abspath(__file__))
)

SALIDAS_DIR = os.path.join(
    BASE_DIR,
    "salidas"
)

os.makedirs(
    SALIDAS_DIR,
    exist_ok=True
)


def limpiar_texto(valor):
    if valor is None:
        return ""

    texto = str(valor).strip().lower()

    texto = "".join(
        caracter
        for caracter in unicodedata.normalize("NFD", texto)
        if not unicodedata.combining(caracter)
    )

    return re.sub(
        r"\s+",
        " ",
        texto,
    )


def nombre_seguro(texto):
    texto = str(texto).strip()

    texto = re.sub(
        r'[\\/:*?"<>|]+',
        "_",
        texto,
    )

    texto = re.sub(
        r"\s+",
        "_",
        texto,
    )

    return texto


def copiar_celda(
    origen,
    destino,
):
    destino.value = origen.value

    if origen.has_style:
        destino.font = copy(
            origen.font
        )

        destino.fill = copy(
            origen.fill
        )

        destino.border = copy(
            origen.border
        )

        destino.alignment = copy(
            origen.alignment
        )

        destino.protection = copy(
            origen.protection
        )

        destino.number_format = (
            origen.number_format
        )


def generar_excel_entrega(
    db: Session,
    entrega_id: int,
):
    entrega = db.scalar(
        select(Entrega).where(
            Entrega.id == entrega_id
        )
    )

    if entrega is None:
        raise ValueError(
            "La entrega no existe."
        )

    registros = db.execute(
        select(
            Folio,
            Lote,
        )
        .join(
            EntregaFolio,
            EntregaFolio.folio_id == Folio.id,
        )
        .join(
            Lote,
            Lote.id == Folio.lote_id,
        )
        .where(
            EntregaFolio.entrega_id == entrega_id
        )
        .order_by(
            Folio.id
        )
    ).all()

    if not registros:
        raise ValueError(
            "La entrega no contiene folios."
        )

    primer_folio, primer_lote = (
        registros[0]
    )

    ruta_primer_maestro = (
        obtener_ruta_maestro(
            primer_lote.hash_archivo,
            primer_lote.nombre_archivo,
        )
    )

    if not os.path.exists(
        ruta_primer_maestro
    ):
        raise ValueError(
            "No se encontró la copia del Excel maestro "
            "correspondiente a esta entrega."
        )

    libro_primero = load_workbook(
        ruta_primer_maestro,
        data_only=False,
    )

    hoja_primera = (
        libro_primero.active
    )

    libro_nuevo = Workbook()

    hoja_nueva = (
        libro_nuevo.active
    )

    hoja_nueva.title = (
        hoja_primera.title
    )

    # Copiar encabezados exactamente
    # como están en el maestro.
    for celda_origen in hoja_primera[1]:
        celda_destino = (
            hoja_nueva.cell(
                row=1,
                column=celda_origen.column,
            )
        )

        copiar_celda(
            celda_origen,
            celda_destino,
        )

    # Buscar idTarjeta.
    columna_id_tarjeta = None

    for posicion, celda in enumerate(
        hoja_primera[1],
        start=1,
    ):
        if limpiar_texto(
            celda.value
        ) == "idtarjeta":
            columna_id_tarjeta = posicion
            break

    if columna_id_tarjeta is None:
        libro_primero.close()

        raise ValueError(
            'El Excel maestro no contiene la columna "idTarjeta".'
        )

    # Conservar anchos de columnas.
    for letra, dimension in (
        hoja_primera
        .column_dimensions
        .items()
    ):
        hoja_nueva.column_dimensions[
            letra
        ].width = dimension.width

    altura_encabezado = (
        hoja_primera
        .row_dimensions[1]
        .height
    )

    if altura_encabezado is not None:
        hoja_nueva.row_dimensions[
            1
        ].height = altura_encabezado

    libro_primero.close()

    nombre_id_tarjeta = (
        f"{entrega.tipo} - {entrega.destino}"
    )

    fila_salida = 2

    libros_abiertos = {}

    try:
        for folio, lote in registros:
            ruta_maestro = (
                obtener_ruta_maestro(
                    lote.hash_archivo,
                    lote.nombre_archivo,
                )
            )

            if not os.path.exists(
                ruta_maestro
            ):
                raise ValueError(
                    "Falta el Excel maestro del lote "
                    f"{lote.nombre_archivo}."
                )

            if ruta_maestro not in libros_abiertos:
                libro = load_workbook(
                    ruta_maestro,
                    data_only=False,
                )

                libros_abiertos[
                    ruta_maestro
                ] = libro

            libro = libros_abiertos[
                ruta_maestro
            ]

            hoja = libro.active

            fila_original = (
                folio.fila_origen
            )

            if fila_original is None:
                raise ValueError(
                    f"El folio {folio.id_cons} "
                    "no tiene fila de origen."
                )

            for celda_origen in (
                hoja[fila_original]
            ):
                celda_destino = (
                    hoja_nueva.cell(
                        row=fila_salida,
                        column=celda_origen.column,
                    )
                )

                copiar_celda(
                    celda_origen,
                    celda_destino,
                )

            # Igual que en la aplicación original:
            # ISSEA - Calvillo
            # CBC - Calvillo
            hoja_nueva.cell(
                row=fila_salida,
                column=columna_id_tarjeta,
            ).value = nombre_id_tarjeta

            altura = (
                hoja
                .row_dimensions[
                    fila_original
                ]
                .height
            )

            if altura is not None:
                hoja_nueva.row_dimensions[
                    fila_salida
                ].height = altura

            fila_salida += 1

    finally:
        for libro in (
            libros_abiertos.values()
        ):
            libro.close()

    fecha = (
        entrega.fecha.strftime(
            "%Y-%m-%d"
        )
        if entrega.fecha
        else "entrega"
    )

    nombre_archivo = (
        f"{fecha}_"
        f"{nombre_seguro(entrega.tipo)}_"
        f"{nombre_seguro(entrega.destino)}.xlsx"
    )

    nombre_interno = (
    f"entrega_{entrega.id}_"
    f"{nombre_archivo}"
)

    ruta_salida = os.path.join(
    SALIDAS_DIR,
    nombre_interno,
)

    libro_nuevo.save(
        ruta_salida
    )

    libro_nuevo.close()

    return (
        ruta_salida,
        nombre_archivo,
    )