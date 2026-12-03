from pydantic import BaseModel, Field


class SolicitudAsignacion(BaseModel):
    tipo: str
    destino: str

    cantidad: int = Field(
        gt=0,
        le=10000,
    )