import uuid
from datetime import datetime, timezone
from sqlalchemy import (
    BigInteger,
    Boolean,
    Column,
    DateTime,
    ForeignKey,
    Integer,
    String,
    Text,
    UniqueConstraint,
)
from sqlalchemy.dialects.postgresql import JSONB, UUID
from sqlalchemy.orm import DeclarativeBase, relationship


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


class Base(DeclarativeBase):
    pass


class Organizzazione(Base):
    """Titolari (PA/SA) e Gestori di PAD verificati tramite IPA / Registro Imprese."""
    __tablename__ = "organizzazioni"

    id = Column(UUID(as_uuid=True), primary_key=True, default=uuid.uuid4)
    tipo = Column(String(20), nullable=False)  # TITOLARE | GESTORE | ENTE_MISTO
    denominazione = Column(String(255), nullable=False)
    codice_fiscale_piva = Column(String(16), unique=True, nullable=False, index=True)
    codice_ipa = Column(String(32), nullable=True)
    pec = Column(String(255), nullable=False)
    cf_rappresentante_legale = Column(String(16), nullable=False)
    nome_rappresentante_legale = Column(String(120), nullable=True)
    cognome_rappresentante_legale = Column(String(120), nullable=True)
    anagrafica_verificata = Column(Boolean, default=False, nullable=False)
    fonte_verifica = Column(String(50), nullable=True)  # IPA | INFOCAMERE | MANUALE
    idanac = Column(String(64), nullable=True)
    created_at = Column(DateTime(timezone=True), default=utcnow, nullable=False)
    updated_at = Column(DateTime(timezone=True), default=utcnow, onupdate=utcnow, nullable=False)


class UtenteRuolo(Base):
    """Mappatura ruoli RBAC per utenti interni AgID e delegati esterni."""
    __tablename__ = "utenti_ruoli"

    id = Column(UUID(as_uuid=True), primary_key=True, default=uuid.uuid4)
    fiscal_code = Column(String(16), nullable=False, index=True)
    email = Column(String(255), nullable=True, index=True)
    ruolo = Column(String(40), nullable=False)
    # Ruoli ammessi: DICHIARANTE, ISTRUTTORE_TECNICO, PROTOCOLLISTA, DIRIGENTE_FIRMATARIO, ADMIN_SISTEMA
    organizzazione_id = Column(UUID(as_uuid=True), ForeignKey("organizzazioni.id"), nullable=True)
    attivo = Column(Boolean, default=True, nullable=False)
    created_at = Column(DateTime(timezone=True), default=utcnow, nullable=False)


class IstanzaCertificazione(Base):
    """Istanza unica end-to-end (compilazione, verifica, istruttoria e certificazione)."""
    __tablename__ = "istanze_certificazione"

    id = Column(UUID(as_uuid=True), primary_key=True, default=uuid.uuid4)
    protocol_number = Column(String(64), unique=True, nullable=False, index=True)
    tipologia = Column(String(40), nullable=False)
    # DICHIARAZIONE_PIATTAFORMA | NUOVO_COMPONENTE | AGGIORNAMENTO_COMPONENTE | RINNOVO
    rules_version = Column(String(32), nullable=False)  # PAD_1.0_CAP_3 | PAD_2.0_ALLEGATO_2
    stato = Column(String(32), nullable=False, default="BOZZA", index=True)
    # BOZZA -> SOTTOMESSA -> PROTOCOLLATA -> IN_ISTRUTTORIA -> OK_REQ2 -> OK_REQ3 -> RIFIUTATA
    # (in caso di richiamo: da SOTTOMESSA/PROTOCOLLATA/IN_ISTRUTTORIA -> IN_INTEGRAZIONE -> SOTTOMESSA -> PROTOCOLLATA)

    # --- NUOVI CAMPI PER REVISIONE E STORICO PROTOCOLLI ---
    revisione = Column(Integer, nullable=False, default=1)
    storico_protocolli = Column(JSONB, nullable=False, default=list)
    # Esempio elemento:
    # {
    #   "revisione": 1,
    #   "stato_precedente": "SOTTOMESSA",
    #   "josh_id_documento": "...",
    #   "josh_numero_protocollo": "...",
    #   "josh_data_protocollo": "2026-12-23T10:15:00+00:00",
    #   "submitted_at": "2026-12-23T10:14:00+00:00",
    #   "richiamata_at": "2026-12-23T12:20:00+00:00",
    #   "richiamata_da_cf": "RSSMRA80A01H501U"
    # }
    recalled_at = Column(DateTime(timezone=True), nullable=True)
    # ------------------------------------------------------
    organizzazione_id = Column(UUID(as_uuid=True), ForeignKey("organizzazioni.id"), nullable=False, index=True)
    platform_name = Column(String(255), nullable=False)
    platform_version = Column(String(64), nullable=False)
    component_uuid_anac = Column(String(36), nullable=True)

    declarant_cf = Column(String(16), nullable=False)
    declarant_full_name = Column(String(255), nullable=False)
    declarant_role = Column(String(120), nullable=False)

    # Dati strutturati della checklist e risultati test PCP (sostituiscono Excel/PDF parsing)
    checklist_items = Column(JSONB, nullable=False, default=list)
    pcp_tests = Column(JSONB, nullable=False, default=list)
    pcp_validation_summary = Column(JSONB, nullable=False, default=dict)
    pdnd_live_verification = Column(JSONB, nullable=True)

    # Integrità & Riferimenti Protocollo Informatico Josh
    payload_sha256 = Column(String(64), nullable=True)
    pdfa_sha256 = Column(String(64), nullable=True)
    pdfa_s3_key = Column(String(255), nullable=True)
    josh_id_documento = Column(String(64), nullable=True)
    josh_numero_protocollo = Column(String(64), nullable=True, index=True)
    josh_data_protocollo = Column(DateTime(timezone=True), nullable=True)

    # Date certificazione e scadenza
    data_inizio_certificazione = Column(DateTime(timezone=True), nullable=True)
    data_scadenza_certificazione = Column(DateTime(timezone=True), nullable=True, index=True)
    note_istruttoria = Column(Text, nullable=True)

    created_at = Column(DateTime(timezone=True), default=utcnow, nullable=False)
    submitted_at = Column(DateTime(timezone=True), nullable=True)
    updated_at = Column(DateTime(timezone=True), default=utcnow, onupdate=utcnow, nullable=False)

    allegati = relationship("IstanzaAllegato", back_populates="istanza", cascade="all, delete-orphan")


class IstanzaAllegato(Base):
    """File caricati ESCLUSIVAMENTE sul portale. Nessun file viene acquisito dalla PEC."""
    __tablename__ = "istanza_allegati"
    __table_args__ = (
        UniqueConstraint("istanza_id", "sha256", name="uq_istanza_allegato_sha256"),
    )

    id = Column(UUID(as_uuid=True), primary_key=True, default=uuid.uuid4)
    istanza_id = Column(UUID(as_uuid=True), ForeignKey("istanze_certificazione.id", ondelete="CASCADE"), nullable=False, index=True)
    categoria = Column(String(40), nullable=False)
    # LOG_PCP | EVIDENZA_REQUISITO | ISTANZA_FIRMATA | DELEGA_FIRMA
    original_filename = Column(String(255), nullable=False)
    detected_mime = Column(String(120), nullable=False)
    size_bytes = Column(BigInteger, nullable=False)
    sha256 = Column(String(64), nullable=False)
    s3_key = Column(String(255), nullable=False)
    plain_s3_key = Column(String(255), nullable=True)  # Documento estratto se busta .p7m

    # Esito verifica firma digitale (CAdES / PAdES / XAdES)
    signature_required = Column(Boolean, default=False, nullable=False)
    signature_format = Column(String(20), nullable=False, default="NONE")  # CAdES | PAdES | XAdES | NONE
    signature_valid = Column(Boolean, default=False, nullable=False)
    signer_cf = Column(String(16), nullable=True)
    signer_cn = Column(String(255), nullable=True)
    signature_details = Column(JSONB, nullable=True)

    uploaded_by_cf = Column(String(16), nullable=False)
    uploaded_at = Column(DateTime(timezone=True), default=utcnow, nullable=False)

    istanza = relationship("IstanzaCertificazione", back_populates="allegati")
    revisione = Column(Integer, nullable=False, default=1)


class AuditTrail(Base):
    """Registro eventi immutabile concatenato (RFC 8785 + SHA-256) - Requisito [3.3.1.3-3]."""
    __tablename__ = "audit_trail"

    id = Column(Integer, primary_key=True, autoincrement=True)
    istanza_id = Column(UUID(as_uuid=True), ForeignKey("istanze_certificazione.id"), nullable=True, index=True)
    event_type = Column(String(64), nullable=False)
    actor_cf = Column(String(16), nullable=False)
    actor_role = Column(String(40), nullable=False)
    actor_ip = Column(String(45), nullable=False)
    details = Column(JSONB, nullable=False, default=dict)
    prev_hash = Column(String(64), nullable=False)
    event_hash = Column(String(64), unique=True, nullable=False)
    created_at = Column(DateTime(timezone=True), default=utcnow, nullable=False)


class OutboxEvent(Base):
    """Pattern Transactional Outbox per sync ANAC real-time, protocollo Josh e PEC."""
    __tablename__ = "outbox_events"

    id = Column(UUID(as_uuid=True), primary_key=True, default=uuid.uuid4)
    aggregate_id = Column(UUID(as_uuid=True), nullable=False, index=True)
    event_type = Column(String(50), nullable=False)  # ANAC_SYNC | JOSH_REGISTER | PEC_NOTIFY
    payload = Column(JSONB, nullable=False)
    status = Column(String(20), default="PENDING", nullable=False, index=True)  # PENDING | DONE | FAILED
    retry_count = Column(Integer, default=0, nullable=False)
    next_retry_at = Column(DateTime(timezone=True), nullable=True)
    last_error = Column(Text, nullable=True)
    created_at = Column(DateTime(timezone=True), default=utcnow, nullable=False)
    processed_at = Column(DateTime(timezone=True), nullable=True)