from functools import lru_cache
from typing import List
from pydantic_settings import BaseSettings, SettingsConfigDict


class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_file=".env", env_file_encoding="utf-8", extra="ignore")

    # App & Sicurezza
    app_name: str = "Portale Certificazione PAD 1.0/2.0"
    debug: bool = False
    session_secret: str
    session_ttl_seconds: int = 7200
    cookie_secure: bool = True
    allowed_origins: str = "*"

    # Database PostgreSQL
    database_url: str = "postgresql+asyncpg://pad_user:changeme_pg@postgres:5432/pad_registry"

    # Object Storage S3 / MinIO (archivio esclusivo allegati portale)
    s3_endpoint_url: str = "http://minio:9000"
    s3_access_key: str = "pad_minio_admin"
    s3_secret_key: str = "changeme_minio_secret"
    s3_bucket_name: str = "pad-attachments"
    s3_region: str = "eu-south-1"

    # Redis & Worker
    redis_url: str = "redis://redis:6379/0"

    # AgID Login OIDC
    agid_login_issuer: str = "https://login.agid.gov.it"
    agid_login_client_id: str = ""
    agid_login_client_secret: str = ""
    agid_login_redirect_uri: str = ""
    agid_login_scopes: str = "openid profile fiscal_number"
    agid_login_demo_mode: bool = True

    # Protocollo Informatico Josh (SOAP WS)
    josh_wsdl_url: str = ""
    josh_username: str = ""
    josh_password: str = ""
    josh_aoo_code: str = "AGID"
    josh_direct_registration: bool = True  # True: protocollazione diretta dal portale; False: associazione PEC senza allegati

    # Namirial SWS (Verifica CAdES/PAdES/XAdES)
    namirial_sws_wsdl: str = ""
    namirial_sws_user: str = ""
    namirial_sws_password: str = ""

    # PDND Interoperabilità & ANAC
    pdnd_auth_url: str = "https://auth.interop.pagopa.it/token.oauth2"
    pdnd_client_id: str = ""
    pdnd_kid: str = ""
    pdnd_private_key_pem: str = ""
    pdnd_purpose_id_pcp: str = ""
    pdnd_purpose_id_anac_sync: str = ""
    pdnd_audience: str = "auth.interop.pagopa.it/client-assertion"
    anac_pcp_base_url: str = ""
    anac_registro_sync_url: str = ""
    anac_uuid_namespace: str = "6ba7b810-9dad-11d1-80b4-00c04fd430c8"

    # IPA & Registro Imprese / INI-PEC
    ipa_api_base_url: str = "https://indicepa.gov.it/api/v1"
    infocamere_api_base_url: str = ""
    infocamere_api_token: str = ""

    @property
    def cors_origins(self) -> List[str]:
        return [o.strip() for o in self.allowed_origins.split(",") if o.strip()]


@lru_cache
def get_settings() -> Settings:
    return Settings()