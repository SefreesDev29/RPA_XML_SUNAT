import os
import sys
from pathlib import Path
from pydantic_settings import BaseSettings, SettingsConfigDict
from pydantic import field_validator
import keyring

AMBIENTE = os.getenv("APP_ENV", "DEV").upper()
SERVICIO = f"RPA_SUNAT_{AMBIENTE}"

BASE_DIR = (
    Path(sys.executable).resolve().parent
    if getattr(sys, "frozen", False) or ("__compiled__" in globals())
    else Path(__file__).resolve().parent
)

def get_secret(key: str, is_required: bool = True) -> str:
    value = keyring.get_password(SERVICIO, key)
    if not value:
        if is_required:
            raise RuntimeError(
                f"Falta la credencial '{key}' en Windows Credential Manager bajo el servicio '{SERVICIO}'."
            )
        else:
            value = ""
    return value

class Settings(BaseSettings):
    model_config = SettingsConfigDict(env_file=BASE_DIR / ".env", env_file_encoding="utf-8", extra="ignore")

    SUNAT_RUC_LPG: str
    SUNAT_RUC_LPE: str
    PATH_CLOUD: str
    PATH_CLOUD_TEST: str = ""

    MAIL_BOX: str = ""
    RECIPIENTS_MAIL_LIST: str | list[str] = ""
    BROWSER_MINIMIZED: bool = True
    SEND_MAIL: bool = True

    @field_validator("RECIPIENTS_MAIL_LIST", mode="after")
    @classmethod
    def parse_recipients(cls, v: str | list[str]) -> list[str]:
        if isinstance(v, str):
            correos = [
                c.strip() for c in v.replace("|", ",").split(",") if c.strip()
            ]
        else:
            correos = [str(c).strip() for c in v if str(c).strip()]

        if not correos:
            raise ValueError(
                "RECIPIENTS_MAIL_LIST debe contener al menos un correo válido."
            )
        return correos

    QUOTA_MORNING: int = 500
    QUOTA_AFTERNOON: int = 500
    QUOTA_NIGHT: int = 1000
    MAX_DAILY_QUOTA: int = 2000
    MAX_ZIP_SIZE_MB: float = 2.5

    @property
    def SUNAT_USER_PROD_LPG(self) -> str:
        return get_secret("USER_LPG")

    @property
    def SUNAT_PASSWORD_PROD_LPG(self) -> str:
        return get_secret("PASS_LPG")

    @property
    def SUNAT_USER_PROD_LPE(self) -> str:
        return get_secret("USER_LPE")

    @property
    def SUNAT_PASSWORD_PROD_LPE(self) -> str:
        return get_secret("PASS_LPE")

    @property
    def TENANT_ID(self) -> str:
        return get_secret("TENANT_ID", self.SEND_MAIL)

    @property
    def CLIENT_ID(self) -> str:
        return get_secret("CLIENT_ID", self.SEND_MAIL)

    @property
    def CLIENT_SECRET(self) -> str:
        return get_secret("CLIENT_SECRET", self.SEND_MAIL)
    
settings = Settings()