import os

from fastapi import (
    FastAPI,
    File,
    Form,
    HTTPException,
    UploadFile,
)
from fastapi.responses import FileResponse
from sqlalchemy import func, select, text

from database import Base, SessionLocal, engine
from models import Folio, Lote
from schemas import SolicitudAsignacion
from services.asignaciones import (
    asignar_folios,
    preparar_asignacion_excel,
)
from services.excel_entregas import (
    generar_excel_entrega,
)
from services.excels import (
    cargar_excel_master,
)
from services.errores import (
    listar_errores,
    registrar_errores_excel,
)
from services.operaciones_centrales import (
    borrar_dashboard,
    dashboard_anios,
    dashboard_datos,
    desactivar_lote,
    generar_control_dispersion_zip,
    generar_layout_central,
    importar_historico_excel,
    obtener_resumen_central,
    reactivar_lote,
)


# ============================================================
# CREAR TABLAS
# ============================================================

Base.metadata.create_all(
    bind=engine
)


# ============================================================
# FASTAPI
# ============================================================

app = FastAPI(
    title="Servidor de Folios",
    version="1.0.0",
)


# ============================================================
# INICIO
# ============================================================

@app.get("/")
def inicio():
    return {
        "mensaje": "Servidor de folios funcionando"
    }


# ============================================================
# ESTADO DEL SERVIDOR
# ============================================================

@app.get("/estado")
def estado():
    try:
        with engine.connect() as conexion:
            conexion.execute(
                text("SELECT 1")
            )

        with SessionLocal() as db:
            resumen = obtener_resumen_central(
                db
            )

        return {
            "servidor": "activo",
            "base_datos": "conectada",
            "folios_disponibles": resumen[
                "folios_disponibles"
            ],
        }

    except Exception as error:
        return {
            "servidor": "activo",
            "base_datos": "error",
            "detalle": str(error),
        }


# ============================================================
# CARGAR EXCEL MAESTRO
# ============================================================

@app.post("/lotes/cargar")
async def cargar_lote(
    archivo: UploadFile = File(...)
):
    nombre = archivo.filename or ""

    if not nombre.lower().endswith(
        (".xlsx", ".xlsm")
    ):
        raise HTTPException(
            status_code=400,
            detail=(
                "Solo se permiten archivos "
                ".xlsx o .xlsm"
            ),
        )

    contenido = await archivo.read()

    if not contenido:
        raise HTTPException(
            status_code=400,
            detail="El archivo está vacío",
        )

    with SessionLocal() as db:
        try:
            resultado = cargar_excel_master(
                db=db,
                nombre_archivo=nombre,
                contenido=contenido,
            )

            lote_id = resultado.get(
                "lote_id"
            )

            reactivado = False

            if lote_id is not None:
                reactivado = reactivar_lote(
                    db,
                    int(lote_id),
                )

            if reactivado:
                resultado[
                    "mensaje"
                ] = (
                    "El lote ya existía y fue reactivado "
                    "en el servidor central."
                )
                resultado[
                    "lote_reactivado"
                ] = True

            db.commit()

            return resultado

        except ValueError as error:
            db.rollback()

            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            db.rollback()

            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# LISTAR LOTES
# ============================================================

@app.get("/lotes")
def listar_lotes():
    with SessionLocal() as db:
        lotes = db.scalars(
            select(Lote)
            .order_by(
                Lote.id.desc()
            )
        ).all()

        return [
            {
                "id": lote.id,
                "archivo": lote.nombre_archivo,
                "total_folios": lote.total_folios,
                "activo": lote.activo,
                "fecha_carga": lote.fecha_carga,
            }
            for lote in lotes
        ]


# ============================================================
# ASIGNACIÓN SIMPLE
# ============================================================
# Esta ruta sirve para pruebas.
# Asigna folios pero NO descarga Excel.
# ============================================================

@app.post("/asignaciones")
def crear_asignacion(
    solicitud: SolicitudAsignacion
):
    with SessionLocal() as db:
        try:
            return asignar_folios(
                db=db,
                tipo=solicitud.tipo,
                destino=solicitud.destino,
                cantidad=solicitud.cantidad,
            )

        except ValueError as error:
            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            db.rollback()

            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# DESCARGAR EXCEL DE UNA ENTREGA EXISTENTE
# ============================================================

@app.get("/entregas/{entrega_id}/excel")
def descargar_excel_entrega(
    entrega_id: int
):
    with SessionLocal() as db:
        try:
            ruta, nombre = (
                generar_excel_entrega(
                    db=db,
                    entrega_id=entrega_id,
                )
            )

            return FileResponse(
                path=ruta,
                filename=nombre,
                media_type=(
                    "application/vnd.openxmlformats-"
                    "officedocument.spreadsheetml.sheet"
                ),
            )

        except ValueError as error:
            raise HTTPException(
                status_code=404,
                detail=str(error),
            )

        except Exception as error:
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# ASIGNAR FOLIOS + GENERAR EXCEL
# ============================================================
# Esta será la ruta principal para la aplicación de escritorio.
#
# Hace todo en una sola operación:
#
# 1. Busca folios disponibles.
# 2. Los bloquea en PostgreSQL.
# 3. Crea la entrega.
# 4. Genera el Excel.
# 5. Si todo sale bien, hace COMMIT.
# 6. Si algo falla, hace ROLLBACK.
# ============================================================

@app.post("/asignaciones/excel")
def crear_asignacion_con_excel(
    solicitud: SolicitudAsignacion
):
    ruta_generada = None

    with SessionLocal() as db:
        try:
            # ------------------------------------------------
            # PREPARAR ASIGNACIÓN
            # ------------------------------------------------

            resultado = (
                preparar_asignacion_excel(
                    db=db,
                    tipo=solicitud.tipo,
                    destino=solicitud.destino,
                    cantidad=solicitud.cantidad,
                )
            )

            entrega_id = (
                resultado["entrega_id"]
            )

            # ------------------------------------------------
            # GENERAR EXCEL
            # ------------------------------------------------

            (
                ruta_generada,
                nombre_archivo,
            ) = generar_excel_entrega(
                db=db,
                entrega_id=entrega_id,
            )

            # ------------------------------------------------
            # CONFIRMAR CAMBIOS
            # ------------------------------------------------
            # Solo se confirma la asignación cuando el Excel
            # realmente pudo generarse.

            db.commit()

            # ------------------------------------------------
            # CONTAR FOLIOS RESTANTES
            # ------------------------------------------------

            disponibles = db.scalar(
                select(
                    func.count(Folio.id)
                ).where(
                    Folio.estado == "disponible"
                )
            )

            # ------------------------------------------------
            # DEVOLVER EXCEL
            # ------------------------------------------------

            return FileResponse(
                path=ruta_generada,
                filename=nombre_archivo,
                media_type=(
                    "application/vnd.openxmlformats-"
                    "officedocument.spreadsheetml.sheet"
                ),
                headers={
                    "X-Entrega-ID": str(
                        entrega_id
                    ),
                    "X-Folios-Disponibles": str(
                        disponibles or 0
                    ),
                    "X-Tipo": resultado[
                        "tipo"
                    ],
                    "X-Destino": resultado[
                        "destino"
                    ],
                    "X-Cantidad": str(
                        resultado[
                            "cantidad"
                        ]
                    ),
                },
            )

        except ValueError as error:
            # Si algo no es válido,
            # no consumir ningún folio.

            db.rollback()

            if (
                ruta_generada
                and os.path.exists(
                    ruta_generada
                )
            ):
                try:
                    os.remove(
                        ruta_generada
                    )
                except Exception:
                    pass

            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            # Cualquier error inesperado también
            # cancela completamente la operación.

            db.rollback()

            if (
                ruta_generada
                and os.path.exists(
                    ruta_generada
                )
            ):
                try:
                    os.remove(
                        ruta_generada
                    )
                except Exception:
                    pass

            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )

# ============================================================
# REGISTRAR EXCEL DE ERRORES
# ============================================================

@app.post("/errores/cargar")
async def cargar_errores(
    archivo: UploadFile = File(...)
):
    nombre = archivo.filename or ""

    if not nombre.lower().endswith(
        (".xlsx", ".xlsm")
    ):
        raise HTTPException(
            status_code=400,
            detail=(
                "Solo se permiten archivos "
                ".xlsx o .xlsm"
            ),
        )

    contenido = await archivo.read()

    if not contenido:
        raise HTTPException(
            status_code=400,
            detail="El archivo está vacío",
        )

    with SessionLocal() as db:
        try:
            resultado = registrar_errores_excel(
                db=db,
                nombre_archivo=nombre,
                contenido=contenido,
            )

            db.commit()

            return resultado

        except ValueError as error:
            db.rollback()

            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            db.rollback()

            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# LISTAR HISTORIAL DE ERRORES
# ============================================================

@app.get("/errores")
def obtener_errores(
    limite: int = 500
):
    with SessionLocal() as db:
        try:
            return listar_errores(
                db=db,
                limite=limite,
            )

        except Exception as error:
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# RESUMEN GENERAL DEL SISTEMA
# ============================================================

@app.get("/resumen")
def obtener_resumen():
    with SessionLocal() as db:
        try:
            return obtener_resumen_central(
                db
            )

        except Exception as error:
            raise HTTPException(
                status_code=500,
                detail=f"Error al obtener resumen: {error}",
            )


# ============================================================
# DESACTIVAR LOTE
# ============================================================

@app.post("/lotes/{lote_id}/desactivar")
def desactivar_lote_endpoint(
    lote_id: int
):
    with SessionLocal() as db:
        try:
            resultado = desactivar_lote(
                db,
                lote_id,
            )
            db.commit()
            return resultado

        except ValueError as error:
            db.rollback()
            raise HTTPException(
                status_code=404,
                detail=str(error),
            )

        except Exception as error:
            db.rollback()
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# GENERAR LAYOUT CENTRAL
# ============================================================

@app.post("/layout/generar")
async def generar_layout_endpoint(
    archivo: UploadFile = File(...),
    prefijo: str = Form(...),
):
    nombre = archivo.filename or "layout.xlsx"

    if not nombre.lower().endswith(
        (".xlsx", ".xlsm")
    ):
        raise HTTPException(
            status_code=400,
            detail="Solo se permiten archivos .xlsx o .xlsm",
        )

    contenido = await archivo.read()

    if not contenido:
        raise HTTPException(
            status_code=400,
            detail="El archivo está vacío",
        )

    if not prefijo.strip():
        raise HTTPException(
            status_code=400,
            detail="El prefijo del Layout es obligatorio",
        )

    ruta_generada = None

    with SessionLocal() as db:
        try:
            resultado = generar_layout_central(
                db=db,
                nombre_archivo=nombre,
                contenido=contenido,
                prefijo=prefijo.strip(),
            )

            ruta_generada = resultado[
                "ruta"
            ]

            db.commit()

            resumen = obtener_resumen_central(
                db
            )

            import json

            return FileResponse(
                path=ruta_generada,
                filename=resultado[
                    "nombre"
                ],
                media_type=(
                    "application/vnd.openxmlformats-"
                    "officedocument.spreadsheetml.sheet"
                ),
                headers={
                    "X-Cantidad": str(
                        resultado["cantidad"]
                    ),
                    "X-Recuperados-Usados": str(
                        resultado["recuperados_usados"]
                    ),
                    "X-Normales-Usados": str(
                        resultado["normales_usados"]
                    ),
                    "X-Layout-Disponibles": str(
                        resumen["folios_disponibles_layout"]
                    ),
                    "X-Distribucion": json.dumps(
                        resultado["distribucion"],
                        ensure_ascii=True,
                        separators=(",", ":"),
                    ),
                },
            )

        except ValueError as error:
            db.rollback()

            if (
                ruta_generada
                and os.path.exists(
                    ruta_generada
                )
            ):
                try:
                    os.remove(
                        ruta_generada
                    )
                except Exception:
                    pass

            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            db.rollback()

            if (
                ruta_generada
                and os.path.exists(
                    ruta_generada
                )
            ):
                try:
                    os.remove(
                        ruta_generada
                    )
                except Exception:
                    pass

            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# CONTROL DE DISPERSION CENTRAL
# ============================================================

@app.get("/control-dispersion")
def control_dispersion_endpoint():
    with SessionLocal() as db:
        try:
            ruta, archivos = (
                generar_control_dispersion_zip(
                    db
                )
            )

            import json

            return FileResponse(
                path=ruta,
                filename=(
                    "CONTROL_DISPERSION.zip"
                ),
                media_type="application/zip",
                headers={
                    "X-Archivos": json.dumps(
                        archivos,
                        ensure_ascii=True,
                        separators=(",", ":"),
                    )
                },
            )

        except ValueError as error:
            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


# ============================================================
# DASHBOARD CENTRAL
# ============================================================

@app.post("/dashboard/historicos/cargar")
async def dashboard_cargar_historico(
    archivo: UploadFile = File(...)
):
    nombre = archivo.filename or "historico.xlsx"
    contenido = await archivo.read()

    if not contenido:
        raise HTTPException(
            status_code=400,
            detail="El archivo está vacío",
        )

    with SessionLocal() as db:
        try:
            resultado = importar_historico_excel(
                db,
                nombre,
                contenido,
            )
            db.commit()
            return resultado

        except ValueError as error:
            db.rollback()
            raise HTTPException(
                status_code=400,
                detail=str(error),
            )

        except Exception as error:
            db.rollback()
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


@app.get("/dashboard/anios")
def dashboard_anios_endpoint():
    with SessionLocal() as db:
        try:
            return {
                "anios": dashboard_anios(
                    db
                )
            }
        except Exception as error:
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


@app.get("/dashboard/datos")
def dashboard_datos_endpoint(
    anio: str = "",
    mes: str = "",
    tipo: str = "",
    destino: str = "",
):
    with SessionLocal() as db:
        try:
            return dashboard_datos(
                db,
                anio=anio,
                mes=mes,
                tipo=tipo,
                destino=destino,
            )
        except Exception as error:
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )


@app.post("/dashboard/borrar")
def dashboard_borrar_endpoint():
    with SessionLocal() as db:
        try:
            resultado = borrar_dashboard(
                db
            )
            db.commit()
            return resultado
        except Exception as error:
            db.rollback()
            raise HTTPException(
                status_code=500,
                detail=f"Error interno: {error}",
            )
