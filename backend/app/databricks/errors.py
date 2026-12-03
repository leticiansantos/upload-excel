"""Map Databricks SDK / SQL connector exceptions to ApiError with pt-BR messages.

Matching is done on the error class names embedded in the message text (e.g. ``[SCHEMA_NOT_FOUND]``),
because the SQL connector only exposes them as text. Order matters: storage/credential errors
come first because some of them are NOT_FOUND sub-classes (``NOT_FOUND.UC_AZURE_CREDENTIAL_NOT_FOUND``).
"""
from __future__ import annotations

import re
from typing import Optional

from ..errors import ApiError

_TOKEN_RE = re.compile(r"(dapi[0-9a-f]{20,}|dkea[0-9a-f]{20,}|eyJ[\w-]+\.[\w-]+\.[\w-]+|Bearer\s+\S+)", re.I)

# (status, code, regex on the raw message, pt-BR message template; {subject} = optional object name)
_RULES: list[tuple[int, str, re.Pattern, str]] = [
    (
        503,
        "STORAGE_UNAVAILABLE",
        re.compile(
            r"UC_[A-Z_]*CREDENTIAL[A-Z_]*|EXTERNAL_LOCATION|STORAGE_ROOT|storage root|"
            r"AbfsRestOperationException|AuthorizationPermissionMismatch|"
            r"(storage|abfss?|s3a?|gs)://\S*.*(403|Forbidden)|"
            r"Failed to (get|acquire) (temporary )?credential",
            re.I,
        ),
        "O local de armazenamento do catálogo está indisponível (credencial de storage inválida). "
        "Fale com o administrador ou escolha outro catálogo.",
    ),
    (
        403,
        "READ_ONLY_TARGET",
        re.compile(r"DELTA_UNSUPPORTED_WRITE_SAMPLE_TABLES|READ_ONLY|read-only|readonly", re.I),
        "O destino {subject}é somente leitura (por exemplo, catálogos samples/system ou compartilhados). "
        "Escolha outro catálogo.",
    ),
    (
        409,
        "TABLE_ALREADY_EXISTS",
        re.compile(r"TABLE_OR_VIEW_ALREADY_EXISTS|TABLE_ALREADY_EXISTS|Table [^ ]+ already exists", re.I),
        "A tabela {subject}já existe. Escolha outro nome ou use o modo overwrite/append.",
    ),
    (
        404,
        "CATALOG_NOT_FOUND",
        re.compile(r"NO_SUCH_CATALOG_EXCEPTION|CATALOG_NOT_FOUND|Catalog '[^']*' does not exist", re.I),
        "O catálogo {subject}não existe ou você não tem acesso a ele.",
    ),
    (
        404,
        "SCHEMA_NOT_FOUND",
        re.compile(r"SCHEMA_NOT_FOUND|Schema '[^']*' does not exist", re.I),
        "O schema {subject}não existe ou você não tem acesso a ele.",
    ),
    (
        404,
        "TABLE_NOT_FOUND",
        re.compile(r"TABLE_OR_VIEW_NOT_FOUND|TABLE_DOES_NOT_EXIST|Table '[^']*' does not exist", re.I),
        "A tabela {subject}não existe ou você não tem acesso a ela.",
    ),
    (
        409,
        "SCHEMA_MISMATCH",
        re.compile(
            r"DELTA_[A-Z_]*(SCHEMA|MERGE|COLUMN|CAST|TYPE|NULL)[A-Z_]*|INSERT_COLUMN_ARITY_MISMATCH|"
            r"INCOMPATIBLE_DATA_FOR_TABLE|UNRESOLVED_COLUMN|CAST_INVALID_INPUT|CAST_OVERFLOW|"
            r"NUMERIC_VALUE_OUT_OF_RANGE|DATATYPE_MISMATCH|_LEGACY_ERROR_TEMP_DELTA",
        ),
        "As colunas do arquivo não são compatíveis com a tabela {subject}existente (nomes ou tipos diferentes). "
        "Ajuste o mapeamento, use o modo overwrite ou grave em uma nova tabela.",
    ),
    (
        403,
        "PERMISSION_DENIED",
        re.compile(r"PERMISSION_DENIED|INSUFFICIENT_PERMISSIONS|does not have [A-Z ]+ (privilege|permission)|"
                   r"User does not have|Forbidden|not authorized|(insufficient|required|invalid) scopes?", re.I),
        "Você não tem permissão para esta operação{subject_on}. Peça ao owner do objeto o privilégio necessário.",
    ),
    (
        503,
        "WAREHOUSE_UNAVAILABLE",
        re.compile(r"warehouse.*(stopped|not running|starting|deleted|does not exist)|"
                   r"(timed? ?out|timeout|Max retry duration|Connection (refused|reset|aborted))", re.I),
        "O SQL Warehouse está indisponível ou demorou demais para iniciar. Tente novamente em alguns minutos.",
    ),
    (
        401,
        "UNAUTHENTICATED",
        re.compile(r"UNAUTHENTICATED|Invalid access token|HTTP 401|Credential was not sent", re.I),
        "Sua sessão no Databricks expirou ou é inválida. Recarregue a página e tente novamente.",
    ),
]


_MSG = {code: template for _s, code, _p, template in _RULES}


def sanitize(text: str, limit: int = 500) -> str:
    """Short, token-free single-paragraph excerpt of an error message."""
    text = _TOKEN_RE.sub("***", str(text))
    text = re.sub(r"\s+", " ", text).strip()
    # drop JVM stack traces the warehouse sometimes appends
    text = re.split(r"\s+at (org|com|scala|java)\.", text, maxsplit=1)[0]
    return text[:limit]


def _fmt(template: str, subject: Optional[str]) -> str:
    return template.format(
        subject=f"{subject} " if subject else "",
        subject_on=f" em {subject}" if subject else "",
    )


def map_exception(exc: BaseException, *, subject: Optional[str] = None) -> ApiError:
    """Translate any exception raised by the SDK / SQL connector into an ApiError.

    ``subject`` (e.g. "`cat`.`sch`.`tbl`") is embedded in the pt-BR message when given.
    """
    if isinstance(exc, ApiError):
        return exc
    raw = sanitize(str(exc) or type(exc).__name__)
    details = {"raw": raw}

    for status, code, pattern, template in _RULES:
        if pattern.search(raw):
            return ApiError(status, code, _fmt(template, subject), details)

    # Fall back on SDK error classes when the text had no recognizable error class.
    try:
        from databricks.sdk import errors as sdk_errors

        if isinstance(exc, sdk_errors.PermissionDenied):
            return ApiError(403, "PERMISSION_DENIED", _fmt(_MSG["PERMISSION_DENIED"], subject), details)
        if isinstance(exc, sdk_errors.NotFound):
            return ApiError(404, "NOT_FOUND", f"Objeto {subject + ' ' if subject else ''}não encontrado.", details)
        if isinstance(exc, (sdk_errors.ResourceAlreadyExists, sdk_errors.AlreadyExists)):
            return ApiError(409, "ALREADY_EXISTS", f"O objeto {subject + ' ' if subject else ''}já existe.", details)
        if isinstance(exc, sdk_errors.Unauthenticated):
            return ApiError(401, "UNAUTHENTICATED", _MSG["UNAUTHENTICATED"], details)
        if isinstance(exc, sdk_errors.BadRequest):
            return ApiError(400, "BAD_REQUEST", "O Databricks recusou a requisição: " + raw[:200], details)
        if isinstance(exc, (sdk_errors.TemporarilyUnavailable, sdk_errors.DeadlineExceeded, sdk_errors.TooManyRequests)):
            return ApiError(503, "DATABRICKS_UNAVAILABLE",
                            "O Databricks está temporariamente indisponível. Tente novamente em instantes.", details)
    except ImportError:  # pragma: no cover
        pass
    try:
        from databricks.sql import exc as sql_exc

        if isinstance(exc, sql_exc.RequestError):
            return ApiError(503, "WAREHOUSE_UNAVAILABLE", _MSG["WAREHOUSE_UNAVAILABLE"], details)
    except ImportError:  # pragma: no cover
        pass

    return ApiError(502, "DATABRICKS_ERROR", "Erro inesperado no Databricks: " + raw[:200], details)
