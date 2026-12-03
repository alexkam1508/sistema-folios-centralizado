from sqlalchemy import func, select
from sqlalchemy.orm import Session

from models import Entrega, EntregaFolio, Folio


DESTINOS_VALIDOS = {
    "Calvillo",
    "Cosio",
    "Pabellon de Arteaga",
    "Palomino Dena",
    "San Francisco de los Romo",
    "San Jose de Gracia",
    "Tepezala",
    "Villa Juarez (Asientos)",
}

TIPOS_VALIDOS = {
    "ISSEA",
    "CBC",
}


def _preparar_asignacion(
    db: Session,
    tipo: str,
    destino: str,
    cantidad: int,
):
    tipo = tipo.strip().upper()
    destino = destino.strip()

    if tipo not in TIPOS_VALIDOS:
        raise ValueError(
            "El tipo debe ser ISSEA o CBC."
        )

    if destino not in DESTINOS_VALIDOS:
        raise ValueError(
            "El destino no es válido."
        )

    if cantidad <= 0:
        raise ValueError(
            "La cantidad debe ser mayor a 0."
        )

    folios = db.scalars(
        select(Folio)
        .where(
            Folio.estado == "disponible"
        )
        .order_by(Folio.id)
        .limit(cantidad)
        .with_for_update(
            skip_locked=True
        )
    ).all()

    if len(folios) < cantidad:
        raise ValueError(
            f"No hay suficientes folios disponibles. "
            f"Se solicitaron {cantidad} y solo hay "
            f"{len(folios)} disponibles en este momento."
        )

    entrega = Entrega(
        tipo=tipo,
        destino=destino,
        cantidad=cantidad,
    )

    db.add(entrega)
    db.flush()

    ids_cons = []

    for folio in folios:
        folio.estado = "asignado"

        db.add(
            EntregaFolio(
                entrega_id=entrega.id,
                folio_id=folio.id,
            )
        )

        ids_cons.append(
            folio.id_cons
        )

    # Guardamos los cambios dentro de la transacción,
    # pero todavía NO hacemos commit.
    db.flush()

    return {
        "entrega_id": entrega.id,
        "tipo": tipo,
        "destino": destino,
        "cantidad": cantidad,
        "folios": ids_cons,
    }


def preparar_asignacion_excel(
    db: Session,
    tipo: str,
    destino: str,
    cantidad: int,
):
    return _preparar_asignacion(
        db=db,
        tipo=tipo,
        destino=destino,
        cantidad=cantidad,
    )


def asignar_folios(
    db: Session,
    tipo: str,
    destino: str,
    cantidad: int,
):
    try:
        resultado = _preparar_asignacion(
            db=db,
            tipo=tipo,
            destino=destino,
            cantidad=cantidad,
        )

        db.commit()

        disponibles = db.scalar(
            select(
                func.count(Folio.id)
            ).where(
                Folio.estado == "disponible"
            )
        )

        resultado[
            "mensaje"
        ] = "Folios asignados correctamente"

        resultado[
            "folios_disponibles"
        ] = disponibles or 0

        return resultado

    except ValueError:
        db.rollback()
        raise

    except Exception:
        db.rollback()
        raise