from io import BytesIO
import unicodedata

from openpyxl import load_workbook
from sqlalchemy import func, select, text

from models import Folio


ESTADO_DISPONIBLE = "disponible"
ESTADO_ASIGNADO = "asignado"
ESTADO_RECUPERADO_ERROR = "recuperado_error"
ESTADO_INACTIVO_RECUPERADO = "inactivo_recuperado"


def _limpiar_texto(valor):
    if valor is None:
        return ""

    texto_valor = str(valor).strip().lower()
    texto_valor = unicodedata.normalize(
        "NFKD",
        texto_valor,
    )
    texto_valor = "".join(
        caracter
        for caracter in texto_valor
        if not unicodedata.combining(caracter)
    )

    return " ".join(
        texto_valor.split()
    )


def _normalizar_folio(valor):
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

    if texto_valor.endswith(".0"):
        parte = texto_valor[:-2]
        if parte.isdigit():
            texto_valor = parte

    return texto_valor


def asegurar_tabla_errores(db):
    db.execute(
        text(
            """
            CREATE TABLE IF NOT EXISTS folios_error (
                id BIGSERIAL PRIMARY KEY,
                folio_id INTEGER NOT NULL REFERENCES folios(id),
                entrega_id INTEGER NULL REFERENCES entregas(id),
                folio_valor TEXT NOT NULL,
                archivo_error TEXT,
                fecha_registro TIMESTAMPTZ NOT NULL DEFAULT CURRENT_TIMESTAMP
            )
            """
        )
    )

    db.execute(
        text(
            """
            CREATE INDEX IF NOT EXISTS ix_folios_error_folio_id
            ON folios_error (folio_id)
            """
        )
    )

    db.execute(
        text(
            """
            CREATE INDEX IF NOT EXISTS ix_folios_error_fecha
            ON folios_error (fecha_registro)
            """
        )
    )


def _extraer_folios_error(nombre_archivo, contenido):
    try:
        libro = load_workbook(
            BytesIO(contenido),
            read_only=True,
            data_only=False,
        )
    except Exception as error:
        raise ValueError(
            f"No fue posible leer el Excel de errores: {error}"
        ) from error

    try:
        hoja = libro.active

        encabezados = [
            _limpiar_texto(celda.value)
            for celda in hoja[1]
        ]

        # El archivo real puede contener ambas columnas.
        # Se prefiere ID CONS porque es el identificador que
        # se compara contra la base central. Si no existe,
        # se aceptan las variantes de No. usadas anteriormente.
        candidatos = (
            "id cons",
            "id_cons",
            "idcons",
            "no.",
            "no",
            "n°",
            "nº",
        )

        columna = None
        encabezado_usado = None

        for candidato in candidatos:
            if candidato in encabezados:
                columna = encabezados.index(candidato) + 1
                encabezado_usado = candidato
                break

        if columna is None:
            raise ValueError(
                (
                    'El Excel de errores debe contener la columna '
                    '"ID CONS" o "No.". No es necesario renombrarla.'
                )
            )

        folios = []

        for fila in hoja.iter_rows(
            min_row=2,
            values_only=True,
        ):
            indice = columna - 1

            if indice >= len(fila):
                continue

            folio = _normalizar_folio(
                fila[indice]
            )

            if folio:
                folios.append(folio)

        if not folios:
            raise ValueError(
                (
                    "El Excel seleccionado no contiene folios "
                    f"en la columna {encabezado_usado}."
                )
            )

        return folios, encabezado_usado

    finally:
        libro.close()


def registrar_errores_excel(
    db,
    nombre_archivo,
    contenido,
):
    asegurar_tabla_errores(db)

    folios_recibidos, encabezado_usado = _extraer_folios_error(
        nombre_archivo,
        contenido,
    )

    # Evitar procesar el mismo ID varias veces si el Excel
    # contiene filas duplicadas.
    folios_unicos = []
    vistos = set()
    duplicados_omitidos = 0

    for folio in folios_recibidos:
        if folio in vistos:
            duplicados_omitidos += 1
            continue

        vistos.add(folio)
        folios_unicos.append(folio)

    total_recibidos = len(folios_recibidos)
    encontrados = 0
    reintegrados = 0
    ya_recuperados = 0
    no_encontrados = 0
    errores_registrados = 0

    for folio_valor in folios_unicos:
        folio = db.scalar(
            select(Folio)
            .where(
                Folio.id_cons == folio_valor
            )
            .with_for_update()
        )

        if folio is None:
            no_encontrados += 1
            continue

        encontrados += 1

        asignacion = db.execute(
            text(
                """
                SELECT entrega_id
                FROM entrega_folios
                WHERE folio_id = :folio_id
                LIMIT 1
                """
            ),
            {
                "folio_id": folio.id,
            },
        ).first()

        entrega_id = (
            asignacion[0]
            if asignacion
            else None
        )

        if (
            folio.estado == ESTADO_RECUPERADO_ERROR
            and asignacion is None
        ):
            ya_recuperados += 1
            continue

        db.execute(
            text(
                """
                INSERT INTO folios_error (
                    folio_id,
                    entrega_id,
                    folio_valor,
                    archivo_error
                )
                VALUES (
                    :folio_id,
                    :entrega_id,
                    :folio_valor,
                    :archivo_error
                )
                """
            ),
            {
                "folio_id": folio.id,
                "entrega_id": entrega_id,
                "folio_valor": folio.id_cons,
                "archivo_error": nombre_archivo,
            },
        )

        errores_registrados += 1

        if asignacion is not None:
            # La relación activa debe liberarse para permitir
            # que este folio pueda ser asignado nuevamente por
            # Layout. El entrega_id anterior queda guardado en
            # folios_error como historial.
            db.execute(
                text(
                    """
                    DELETE FROM entrega_folios
                    WHERE folio_id = :folio_id
                    """
                ),
                {
                    "folio_id": folio.id,
                },
            )

            reintegrados += 1

        lote_activo = db.execute(
            text(
                """
                SELECT activo
                FROM lotes
                WHERE id = :lote_id
                """
            ),
            {"lote_id": folio.lote_id},
        ).scalar()

        folio.estado = (
            ESTADO_RECUPERADO_ERROR
            if bool(lote_activo)
            else ESTADO_INACTIVO_RECUPERADO
        )

    db.flush()

    recuperados_disponibles = db.execute(
        text(
            """
            SELECT COUNT(*)
            FROM folios f
            INNER JOIN lotes l ON l.id = f.lote_id
            WHERE l.activo = TRUE
              AND f.estado = :estado
            """
        ),
        {"estado": ESTADO_RECUPERADO_ERROR},
    ).scalar() or 0

    normales_disponibles = db.execute(
        text(
            """
            SELECT COUNT(*)
            FROM folios f
            INNER JOIN lotes l ON l.id = f.lote_id
            WHERE l.activo = TRUE
              AND f.estado = :estado
            """
        ),
        {"estado": ESTADO_DISPONIBLE},
    ).scalar() or 0

    return {
        "mensaje": "Excel de errores procesado correctamente.",
        "archivo": nombre_archivo,
        "columna_utilizada": encabezado_usado,
        "folios_recibidos": total_recibidos,
        "folios_unicos": len(folios_unicos),
        "duplicados_omitidos": duplicados_omitidos,
        "folios_encontrados": encontrados,
        "reintegrados_para_layout": reintegrados,
        "ya_recuperados": ya_recuperados,
        "no_encontrados": no_encontrados,
        "errores_registrados": errores_registrados,
        "folios_recuperados_disponibles": recuperados_disponibles,
        "folios_normales_disponibles": normales_disponibles,
        "total_disponible_layout": (
            recuperados_disponibles
            + normales_disponibles
        ),
    }


def listar_errores(db, limite=500):
    asegurar_tabla_errores(db)

    limite = max(
        1,
        min(int(limite), 5000),
    )

    filas = db.execute(
        text(
            """
            SELECT
                fe.id,
                f.id_cons,
                fe.entrega_id,
                e.tipo,
                e.destino,
                fe.archivo_error,
                fe.fecha_registro,
                f.estado
            FROM folios_error fe
            INNER JOIN folios f
                ON f.id = fe.folio_id
            LEFT JOIN entregas e
                ON e.id = fe.entrega_id
            ORDER BY fe.id DESC
            LIMIT :limite
            """
        ),
        {
            "limite": limite,
        },
    ).all()

    return [
        {
            "id": fila[0],
            "id_cons": fila[1],
            "entrega_id": fila[2],
            "tipo_anterior": fila[3],
            "destino_anterior": fila[4],
            "archivo_error": fila[5],
            "fecha_registro": fila[6],
            "estado_actual": fila[7],
        }
        for fila in filas
    ]
