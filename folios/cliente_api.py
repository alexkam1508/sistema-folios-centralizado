import os
import json
import zipfile

import requests


API_URL = os.getenv(
    "FOLIOS_API_URL",
    "http://127.0.0.1:8000"
).rstrip("/")


def _detalle_error(respuesta):
    try:
        datos = respuesta.json()

        if isinstance(datos, dict):
            return str(
                datos.get(
                    "detail",
                    datos
                )
            )

        return str(datos)

    except Exception:
        return (
            respuesta.text
            or f"HTTP {respuesta.status_code}"
        )


def _get(ruta, timeout=5):
    try:
        respuesta = requests.get(
            f"{API_URL}{ruta}",
            timeout=timeout,
        )

        respuesta.raise_for_status()

        return respuesta.json()

    except requests.HTTPError as error:
        respuesta = error.response

        if respuesta is not None:
            detalle = _detalle_error(
                respuesta
            )

            raise ConnectionError(
                (
                    "El servidor rechazó la solicitud: "
                    f"{detalle}"
                )
            ) from error

        raise ConnectionError(
            f"Error HTTP al consultar el servidor: {error}"
        ) from error

    except requests.RequestException as error:
        raise ConnectionError(
            (
                "No fue posible conectar con el servidor: "
                f"{error}"
            )
        ) from error


def obtener_estado():
    return _get(
        "/estado"
    )


def obtener_resumen():
    return _get(
        "/resumen"
    )


def obtener_lotes():
    return _get(
        "/lotes"
    )


def cargar_lote(ruta_archivo):
    if not os.path.isfile(
        ruta_archivo
    ):
        raise FileNotFoundError(
            (
                "No se encontró el archivo seleccionado: "
                f"{ruta_archivo}"
            )
        )

    nombre_archivo = os.path.basename(
        ruta_archivo
    )

    extension = os.path.splitext(
        nombre_archivo
    )[1].lower()

    if extension not in (
        ".xlsx",
        ".xlsm",
    ):
        raise ValueError(
            (
                "Solo se pueden cargar archivos "
                ".xlsx o .xlsm"
            )
        )

    tipo_mime = (
        "application/vnd.openxmlformats-"
        "officedocument.spreadsheetml.sheet"
    )

    try:
        with open(
            ruta_archivo,
            "rb"
        ) as archivo:

            respuesta = requests.post(
                f"{API_URL}/lotes/cargar",
                files={
                    "archivo": (
                        nombre_archivo,
                        archivo,
                        tipo_mime,
                    )
                },
                timeout=120,
            )

        if not respuesta.ok:
            detalle = _detalle_error(
                respuesta
            )

            raise ConnectionError(
                (
                    "El servidor no pudo cargar el Excel: "
                    f"{detalle}"
                )
            )

        return respuesta.json()

    except ConnectionError:
        raise

    except requests.RequestException as error:
        raise ConnectionError(
            (
                "No fue posible enviar el Excel "
                "al servidor: "
                f"{error}"
            )
        ) from error


def generar_excel_servidor(
    tipo,
    destino,
    cantidad,
    ruta_salida
):
    """
    Solicita al servidor una asignación ISSEA/CBC y guarda
    el Excel devuelto en ruta_salida.

    La asignación se realiza en PostgreSQL mediante:
    POST /asignaciones/excel
    """

    tipo = str(tipo).strip().upper()
    destino = str(destino).strip()

    if tipo not in (
        "ISSEA",
        "CBC",
    ):
        raise ValueError(
            "Solo se permite generar ISSEA o CBC desde esta función."
        )

    if not destino:
        raise ValueError(
            "Debes indicar un destino."
        )

    try:
        cantidad = int(cantidad)
    except (TypeError, ValueError) as error:
        raise ValueError(
            "La cantidad debe ser un número entero."
        ) from error

    if cantidad <= 0:
        raise ValueError(
            "La cantidad debe ser mayor que cero."
        )

    ruta_salida = os.path.abspath(
        ruta_salida
    )

    carpeta = os.path.dirname(
        ruta_salida
    )

    if carpeta:
        os.makedirs(
            carpeta,
            exist_ok=True
        )

    ruta_temporal = (
        ruta_salida
        + ".descarga"
    )

    try:
        respuesta = requests.post(
            f"{API_URL}/asignaciones/excel",
            json={
                "tipo": tipo,
                "destino": destino,
                "cantidad": cantidad,
            },
            timeout=180,
        )

        if not respuesta.ok:
            detalle = _detalle_error(
                respuesta
            )

            raise ConnectionError(
                (
                    "El servidor no pudo generar "
                    "la entrega: "
                    f"{detalle}"
                )
            )

        contenido = respuesta.content

        if not contenido:
            raise ConnectionError(
                "El servidor respondió sin contenido de Excel."
            )

        try:
            with open(
                ruta_temporal,
                "wb"
            ) as archivo:
                archivo.write(
                    contenido
                )

            os.replace(
                ruta_temporal,
                ruta_salida
            )

        except Exception:
            if os.path.exists(
                ruta_temporal
            ):
                try:
                    os.remove(
                        ruta_temporal
                    )
                except Exception:
                    pass

            raise

        entrega_id = respuesta.headers.get(
            "X-Entrega-ID",
            ""
        )

        disponibles = respuesta.headers.get(
            "X-Folios-Disponibles",
            ""
        )

        cantidad_confirmada = respuesta.headers.get(
            "X-Cantidad",
            str(cantidad)
        )

        tipo_confirmado = respuesta.headers.get(
            "X-Tipo",
            tipo
        )

        destino_confirmado = respuesta.headers.get(
            "X-Destino",
            destino
        )

        return {
            "entrega_id": entrega_id,
            "folios_disponibles": disponibles,
            "cantidad": cantidad_confirmada,
            "tipo": tipo_confirmado,
            "destino": destino_confirmado,
            "ruta": ruta_salida,
        }

    except ConnectionError:
        raise

    except requests.RequestException as error:
        raise ConnectionError(
            (
                "No fue posible comunicarse con "
                "el servidor para generar el Excel: "
                f"{error}"
            )
        ) from error


def registrar_errores_servidor(ruta_archivo):
    if not os.path.isfile(ruta_archivo):
        raise FileNotFoundError(
            (
                "No se encontró el archivo de errores: "
                f"{ruta_archivo}"
            )
        )

    nombre_archivo = os.path.basename(
        ruta_archivo
    )

    extension = os.path.splitext(
        nombre_archivo
    )[1].lower()

    if extension not in (
        ".xlsx",
        ".xlsm",
    ):
        raise ValueError(
            (
                "Solo se pueden registrar archivos "
                ".xlsx o .xlsm"
            )
        )

    tipo_mime = (
        "application/vnd.openxmlformats-"
        "officedocument.spreadsheetml.sheet"
    )

    try:
        with open(
            ruta_archivo,
            "rb"
        ) as archivo:
            respuesta = requests.post(
                f"{API_URL}/errores/cargar",
                files={
                    "archivo": (
                        nombre_archivo,
                        archivo,
                        tipo_mime,
                    )
                },
                timeout=180,
            )

        if not respuesta.ok:
            detalle = _detalle_error(
                respuesta
            )

            raise ConnectionError(
                (
                    "El servidor no pudo registrar "
                    "el Excel de errores: "
                    f"{detalle}"
                )
            )

        return respuesta.json()

    except ConnectionError:
        raise

    except requests.RequestException as error:
        raise ConnectionError(
            (
                "No fue posible enviar el Excel "
                "de errores al servidor: "
                f"{error}"
            )
        ) from error


def obtener_errores(limite=500):
    try:
        limite = int(limite)
    except (TypeError, ValueError):
        limite = 500

    limite = max(
        1,
        min(limite, 5000),
    )

    return _get(
        f"/errores?limite={limite}",
        timeout=15,
    )


def desactivar_lote_servidor(lote_id):
    try:
        lote_id = int(lote_id)
    except (TypeError, ValueError) as error:
        raise ValueError("El identificador del lote no es válido.") from error

    try:
        respuesta = requests.post(
            f"{API_URL}/lotes/{lote_id}/desactivar",
            timeout=30,
        )

        if not respuesta.ok:
            raise ConnectionError(
                "El servidor no pudo desactivar el lote: "
                f"{_detalle_error(respuesta)}"
            )

        return respuesta.json()

    except ConnectionError:
        raise
    except requests.RequestException as error:
        raise ConnectionError(
            f"No fue posible desactivar el lote en el servidor: {error}"
        ) from error


def generar_layout_servidor(
    ruta_archivo,
    prefijo,
    ruta_salida,
):
    if not os.path.isfile(ruta_archivo):
        raise FileNotFoundError(
            f"No se encontró el Layout seleccionado: {ruta_archivo}"
        )

    prefijo = str(prefijo or "").strip()
    if not prefijo:
        raise ValueError("El prefijo del Layout es obligatorio.")

    ruta_salida = os.path.abspath(ruta_salida)
    temporal = ruta_salida + ".descarga"

    try:
        with open(ruta_archivo, "rb") as archivo:
            respuesta = requests.post(
                f"{API_URL}/layout/generar",
                files={
                    "archivo": (
                        os.path.basename(ruta_archivo),
                        archivo,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                },
                data={"prefijo": prefijo},
                timeout=300,
            )

        if not respuesta.ok:
            raise ConnectionError(
                "El servidor no pudo generar el Layout: "
                f"{_detalle_error(respuesta)}"
            )

        with open(temporal, "wb") as salida:
            salida.write(respuesta.content)
        os.replace(temporal, ruta_salida)

        distribucion = {}
        texto_distribucion = respuesta.headers.get(
            "X-Distribucion",
            "",
        )
        if texto_distribucion:
            try:
                distribucion = json.loads(texto_distribucion)
            except Exception:
                distribucion = {}

        return {
            "ruta": ruta_salida,
            "cantidad": int(respuesta.headers.get("X-Cantidad", "0") or 0),
            "recuperados_usados": int(
                respuesta.headers.get("X-Recuperados-Usados", "0") or 0
            ),
            "normales_usados": int(
                respuesta.headers.get("X-Normales-Usados", "0") or 0
            ),
            "layout_disponibles": int(
                respuesta.headers.get("X-Layout-Disponibles", "0") or 0
            ),
            "distribucion": distribucion,
        }

    except ConnectionError:
        if os.path.exists(temporal):
            try:
                os.remove(temporal)
            except Exception:
                pass
        raise
    except requests.RequestException as error:
        if os.path.exists(temporal):
            try:
                os.remove(temporal)
            except Exception:
                pass
        raise ConnectionError(
            f"No fue posible comunicarse con el servidor para generar Layout: {error}"
        ) from error


def descargar_control_dispersion(carpeta_salida):
    carpeta_salida = os.path.abspath(carpeta_salida)
    os.makedirs(carpeta_salida, exist_ok=True)
    zip_temporal = os.path.join(
        carpeta_salida,
        ".control_dispersion_descarga.zip",
    )

    try:
        respuesta = requests.get(
            f"{API_URL}/control-dispersion",
            timeout=300,
        )

        if not respuesta.ok:
            raise ConnectionError(
                "El servidor no pudo generar el Control de dispersión: "
                f"{_detalle_error(respuesta)}"
            )

        with open(zip_temporal, "wb") as archivo:
            archivo.write(respuesta.content)

        extraidos = []
        with zipfile.ZipFile(zip_temporal, "r") as zf:
            for info in zf.infolist():
                nombre = os.path.basename(info.filename)
                if not nombre:
                    continue
                destino = os.path.join(carpeta_salida, nombre)
                with zf.open(info, "r") as origen, open(destino, "wb") as salida:
                    salida.write(origen.read())
                extraidos.append(destino)

        try:
            os.remove(zip_temporal)
        except Exception:
            pass

        return extraidos

    except ConnectionError:
        if os.path.exists(zip_temporal):
            try:
                os.remove(zip_temporal)
            except Exception:
                pass
        raise
    except requests.RequestException as error:
        if os.path.exists(zip_temporal):
            try:
                os.remove(zip_temporal)
            except Exception:
                pass
        raise ConnectionError(
            f"No fue posible descargar el Control de dispersión: {error}"
        ) from error


def importar_historico_dashboard_servidor(ruta_archivo):
    if not os.path.isfile(ruta_archivo):
        raise FileNotFoundError(
            f"No se encontró el histórico seleccionado: {ruta_archivo}"
        )

    try:
        with open(ruta_archivo, "rb") as archivo:
            respuesta = requests.post(
                f"{API_URL}/dashboard/historicos/cargar",
                files={
                    "archivo": (
                        os.path.basename(ruta_archivo),
                        archivo,
                        "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                    )
                },
                timeout=300,
            )

        if not respuesta.ok:
            raise ConnectionError(
                "El servidor no pudo importar el histórico: "
                f"{_detalle_error(respuesta)}"
            )

        return respuesta.json()

    except ConnectionError:
        raise
    except requests.RequestException as error:
        raise ConnectionError(
            f"No fue posible enviar el histórico al servidor: {error}"
        ) from error


def obtener_anios_dashboard():
    datos = _get(
        "/dashboard/anios",
        timeout=30,
    )
    return datos.get("anios", [])


def obtener_datos_dashboard(
    anio="",
    mes="",
    tipo="",
    destino="",
):
    try:
        respuesta = requests.get(
            f"{API_URL}/dashboard/datos",
            params={
                "anio": anio or "",
                "mes": mes or "",
                "tipo": tipo or "",
                "destino": destino or "",
            },
            timeout=30,
        )

        if not respuesta.ok:
            raise ConnectionError(
                "El servidor no pudo consultar el Dashboard: "
                f"{_detalle_error(respuesta)}"
            )

        return respuesta.json()

    except ConnectionError:
        raise
    except requests.RequestException as error:
        raise ConnectionError(
            f"No fue posible consultar el Dashboard: {error}"
        ) from error


def borrar_dashboard_servidor():
    try:
        respuesta = requests.post(
            f"{API_URL}/dashboard/borrar",
            timeout=30,
        )
        if not respuesta.ok:
            raise ConnectionError(
                "El servidor no pudo limpiar el Dashboard: "
                f"{_detalle_error(respuesta)}"
            )
        return respuesta.json()
    except ConnectionError:
        raise
    except requests.RequestException as error:
        raise ConnectionError(
            f"No fue posible limpiar el Dashboard: {error}"
        ) from error

