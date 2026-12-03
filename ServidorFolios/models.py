from sqlalchemy import (
    BigInteger,
    Boolean,
    Column,
    DateTime,
    ForeignKey,
    Integer,
    String,
    func,
)
from sqlalchemy.orm import relationship

from database import Base


class Lote(Base):
    __tablename__ = "lotes"

    id = Column(BigInteger, primary_key=True, autoincrement=True)
    nombre_archivo = Column(String(255), nullable=False)
    hash_archivo = Column(String(64), nullable=False, unique=True)

    fecha_carga = Column(
        DateTime(timezone=True),
        nullable=False,
        server_default=func.now(),
    )

    total_folios = Column(Integer, nullable=False, default=0)
    activo = Column(Boolean, nullable=False, default=True)

    folios = relationship(
        "Folio",
        back_populates="lote",
        cascade="all, delete-orphan",
    )


class Folio(Base):
    __tablename__ = "folios"

    id = Column(BigInteger, primary_key=True, autoincrement=True)

    lote_id = Column(
        BigInteger,
        ForeignKey("lotes.id", ondelete="CASCADE"),
        nullable=False,
    )

    id_cons = Column(
        String(150),
        nullable=False,
        unique=True,
        index=True,
    )

    fila_origen = Column(Integer, nullable=True)

    estado = Column(
        String(30),
        nullable=False,
        default="disponible",
        index=True,
    )

    lote = relationship(
        "Lote",
        back_populates="folios",
    )

    asignacion = relationship(
        "EntregaFolio",
        back_populates="folio",
        uselist=False,
    )


class Entrega(Base):
    __tablename__ = "entregas"

    id = Column(BigInteger, primary_key=True, autoincrement=True)

    tipo = Column(
        String(30),
        nullable=False,
    )

    destino = Column(
        String(150),
        nullable=False,
    )

    cantidad = Column(
        Integer,
        nullable=False,
    )

    fecha = Column(
        DateTime(timezone=True),
        nullable=False,
        server_default=func.now(),
    )

    folios = relationship(
        "EntregaFolio",
        back_populates="entrega",
        cascade="all, delete-orphan",
    )


class EntregaFolio(Base):
    __tablename__ = "entrega_folios"

    id = Column(BigInteger, primary_key=True, autoincrement=True)

    entrega_id = Column(
        BigInteger,
        ForeignKey("entregas.id", ondelete="CASCADE"),
        nullable=False,
    )

    folio_id = Column(
        BigInteger,
        ForeignKey("folios.id", ondelete="RESTRICT"),
        nullable=False,
        unique=True,
    )

    entrega = relationship(
        "Entrega",
        back_populates="folios",
    )

    folio = relationship(
        "Folio",
        back_populates="asignacion",
    )