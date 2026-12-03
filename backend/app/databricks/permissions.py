"""Pre-flight permission checks for a target catalog.schema (as the calling user).

Permission model (verified against the real workspace, see the layer report):
- ``grants.get_effective(type, name, principal=<user>)`` returns the user's own grants AND the grants of
  groups the user belongs to (e.g. ``account users``), including privileges inherited from parents
  (``inherited_from_name``). It does NOT reflect ownership, so ownership is checked separately.
- The owner of a securable has every privilege on that securable. Ownership of a PARENT does not grant data
  privileges on children (a schema owner got PERMISSION_DENIED on INSERT into a table owned by someone else).
- Writing into an existing table (INSERT INTO, and CREATE OR REPLACE TABLE ... AS SELECT) needs MODIFY **and**
  SELECT on the table (or ownership / ALL PRIVILEGES). Neither ownership nor MANAGE is required for
  CREATE OR REPLACE; the table keeps its owner.
- Grants can be fine while storage is broken (e.g. UC_AZURE_CREDENTIAL_NOT_FOUND), so CREATE TABLE and
  the staging volume write are confirmed with cheap real probes.
"""
from __future__ import annotations

import logging
import threading
import time
import uuid
from dataclasses import dataclass
from typing import Optional

from databricks.sdk.errors import NotFound, PermissionDenied

from ..errors import ApiError
from ..models import Check, TableIntent, Target, TargetCheckResponse
from .client import DbContext, _cache_key, execute
from .errors import map_exception
from .identifiers import full_name, quote, validate_identifier, validate_sanitized
from .volume import delete_file, staging_root, staging_volume, upload_bytes

log = logging.getLogger(__name__)

ALL = "ALL_PRIVILEGES"
_PROBE_TTL_S = 300
_probe_cache: dict[tuple, float] = {}
_probe_lock = threading.Lock()


@dataclass
class _Securable:
    kind: str  # catalog | schema | table | volume
    name: str  # dotted full name
    owner: Optional[str]
    privs: Optional[set[str]]  # None = could not be determined
    partial: bool = False  # True when privs came from a fallback that may miss group grants


# ---- identity / ownership ---------------------------------------------------------------------

class _Who:
    def __init__(self, ctx: DbContext):
        self.ctx = ctx
        self.user = ctx.user_name
        self.groups = set(ctx.groups) | {"account users"}
        self._membership: dict[str, Optional[bool]] = {}

    def is_me(self, owner: Optional[str]) -> Optional[bool]:
        """True/False if we can tell whether ``owner`` is the user or one of their groups, None if unknown."""
        if not owner:
            return None
        if owner == self.user or owner in self.groups:
            return True
        # Workspace system groups surface in UC as _workspace_admins_<ws>/_workspace_users_<ws>.
        if owner.startswith("_workspace_admins_"):
            return "admins" in self.groups
        if owner.startswith("_workspace_users_"):
            return "users" in self.groups
        if "@" in owner:  # another user
            return False
        if owner not in self._membership:
            self._membership[owner] = self._sql_membership(owner)
        return self._membership[owner]

    def _sql_membership(self, group: str) -> Optional[bool]:
        try:
            rows = execute(self.ctx, "SELECT is_account_group_member(:g) AS a, is_member(:g) AS w", {"g": group})
            return bool(rows and (rows[0]["a"] or rows[0]["w"]))
        except Exception as exc:  # pragma: no cover - best effort
            log.info("group membership check failed: %s", type(exc).__name__)
            return None


def _effective(ctx: DbContext, who: _Who, kind: str, name: str) -> tuple[Optional[set[str]], bool]:
    """(privileges, partial). Raises NotFound if the securable does not exist."""
    try:
        res = ctx.ws.grants.get_effective(kind, name, principal=who.user)
        privs: set[str] = set()
        for a in res.privilege_assignments or []:
            for p in a.privileges or []:
                if p.privilege is not None:
                    privs.add(p.privilege.value)
        return privs, False
    except NotFound:
        raise
    except Exception as exc:  # scope/permission problems under OBO → SQL fallback
        log.info("get_effective(%s) failed (%s); falling back to SHOW GRANTS", kind, type(exc).__name__)
    try:
        parts = name.split(".")
        rows = execute(ctx, f"SHOW GRANTS `{who.user.replace('`', '')}` ON {kind.upper()} {quote(*parts)}")
        return {str(r.get("ActionType", "")).upper().replace(" ", "_") for r in rows}, True
    except Exception as exc:
        log.info("SHOW GRANTS fallback failed (%s)", type(exc).__name__)
        return None, True


def _has(sec: _Securable, who: _Who, *privs: str) -> Optional[bool]:
    """True if the user holds all ``privs`` on ``sec`` (owner / ALL PRIVILEGES count); None = unknown."""
    mine = who.is_me(sec.owner)
    if mine:
        return True
    if sec.privs is None:
        return None
    if ALL in sec.privs or all(p in sec.privs for p in privs):
        return True
    if sec.partial or mine is None and sec.owner and "@" not in sec.owner:
        return None
    return False


def _priv_sql(p: str) -> str:
    return p.replace("_", " ")


# ---- probes -----------------------------------------------------------------------------------

def _probe_cached(key: tuple) -> bool:
    with _probe_lock:
        ts = _probe_cache.get(key)
        return ts is not None and time.time() - ts < _PROBE_TTL_S


def _probe_store(key: tuple) -> None:
    with _probe_lock:
        _probe_cache[key] = time.time()


def probe_create_table(ctx: DbContext, catalog: str, schema: str) -> Optional[ApiError]:
    """CREATE + DROP a tiny table. Returns None on success or the mapped ApiError."""
    key = ("table", _cache_key(ctx.token), catalog, schema)
    if _probe_cached(key):
        return None
    probe = quote(catalog, schema, f"_excel_to_delta_probe_{uuid.uuid4().hex[:8]}")
    err: Optional[ApiError] = None
    try:
        execute(ctx, f"CREATE TABLE {probe} (id INT) COMMENT 'probe do app excel-to-delta (removida em seguida)'")
    except Exception as exc:
        err = map_exception(exc, subject=quote(catalog, schema))
    finally:
        try:
            execute(ctx, f"DROP TABLE IF EXISTS {probe}")
        except Exception as exc:  # pragma: no cover
            log.warning("could not drop probe table %s: %s", probe, type(exc).__name__)
    if err is None:
        _probe_store(key)
    return err


def probe_volume_write(ctx: DbContext) -> Optional[ApiError]:
    """Upload + delete a tiny file under <staging>/_probe/. Returns None on success or the mapped ApiError."""
    key = ("volume", _cache_key(ctx.token), staging_root())
    if _probe_cached(key):
        return None
    path = f"{staging_root()}/_probe/{uuid.uuid4().hex}.txt"
    try:
        upload_bytes(ctx, b"probe", path)
    except ApiError as exc:
        return exc
    try:
        delete_file(ctx, path)
    except ApiError as exc:
        log.warning("could not delete probe file: %s", exc.code)
    _probe_store(key)
    return None


# ---- public API -------------------------------------------------------------------------------

def check_target(ctx: DbContext, target: Target, tables: Optional[list[TableIntent]] = None) -> TargetCheckResponse:
    cat = validate_identifier(target.catalog, "catálogo")
    sch = validate_identifier(target.schema_, "schema")
    who = _Who(ctx)
    me = who.user
    qcat, qsch = quote(cat), quote(cat, sch)
    checks: list[Check] = []
    can_create_schema = False

    def add(name: str, ok: bool, message: str, table: Optional[str] = None, reason: Optional[str] = None) -> bool:
        checks.append(Check(name=name, ok=ok, message=message, table=table, reason=reason))
        return ok

    def done() -> TargetCheckResponse:
        return TargetCheckResponse(target=target, ok=bool(checks) and all(c.ok for c in checks),
                                   checks=checks, can_create_schema=can_create_schema)

    # -- catalog
    try:
        info = ctx.ws.catalogs.get(cat)
        cat_owner = info.owner
    except NotFound:
        add("CATALOG_EXISTS", False, f"O catálogo {qcat} não existe ou você não tem acesso a ele.")
        return done()
    except PermissionDenied:
        cat_owner = None
    except Exception as exc:
        raise map_exception(exc, subject=qcat) from exc
    add("CATALOG_EXISTS", True, f"O catálogo {qcat} existe.")

    try:
        privs, partial = _effective(ctx, who, "catalog", cat)
    except NotFound:
        privs, partial = None, True
    csec = _Securable("catalog", cat, cat_owner, privs, partial)
    use_cat = _has(csec, who, "USE_CATALOG")
    if use_cat is False:
        add("USE_CATALOG", False, f"Você não tem o privilégio USE CATALOG no catálogo {qcat}. "
                                  f"Peça ao owner do catálogo: GRANT USE CATALOG ON CATALOG {qcat} TO `{me}`.")
        return done()
    add("USE_CATALOG", True, f"Você tem USE CATALOG em {qcat}." if use_cat else
        f"Não foi possível confirmar USE CATALOG em {qcat}; será validado na gravação.")

    # -- schema
    try:
        sinfo = ctx.ws.schemas.get(full_name(cat, sch))
        sch_owner = sinfo.owner
        schema_exists = True
    except NotFound:
        schema_exists = False
    except PermissionDenied:
        schema_exists, sch_owner = True, None
    except Exception as exc:
        raise map_exception(exc, subject=qsch) from exc

    if not schema_exists:
        add("SCHEMA_EXISTS", False, f"O schema {qsch} não existe.")
        can = _has(csec, who, "CREATE_SCHEMA")
        can_create_schema = can is not False
        if can is False:
            add("CREATE_SCHEMA", False, f"Você não tem o privilégio CREATE SCHEMA no catálogo {qcat}. Peça ao owner "
                                        f"do catálogo: GRANT CREATE SCHEMA ON CATALOG {qcat} TO `{me}`.")
        else:
            add("CREATE_SCHEMA", True, f"Você pode criar o schema {qsch}." if can else
                f"Não foi possível confirmar CREATE SCHEMA em {qcat}; tente criar o schema.")
        _check_volume(ctx, who, add)
        return done()
    add("SCHEMA_EXISTS", True, f"O schema {qsch} existe.")

    try:
        privs, partial = _effective(ctx, who, "schema", f"{cat}.{sch}")
    except NotFound:
        privs, partial = None, True
    ssec = _Securable("schema", f"{cat}.{sch}", sch_owner, privs, partial)

    use_sch = _has(ssec, who, "USE_SCHEMA")
    if use_sch is False:
        add("USE_SCHEMA", False, f"Você não tem o privilégio USE SCHEMA no schema {qsch}. Peça ao owner do schema: "
                                 f"GRANT USE SCHEMA ON SCHEMA {qsch} TO `{me}`.")
    else:
        add("USE_SCHEMA", True, f"Você tem USE SCHEMA em {qsch}." if use_sch else
            f"Não foi possível confirmar USE SCHEMA em {qsch}; será validado na gravação.")

    create = _has(ssec, who, "CREATE_TABLE")
    if create is False:
        add("CREATE_TABLE", False, f"Você não tem o privilégio CREATE TABLE no schema {qsch}. Peça ao owner do "
                                   f"schema: GRANT CREATE TABLE ON SCHEMA {qsch} TO `{me}`.")
    elif use_sch is False:
        add("CREATE_TABLE", False, f"Sem USE SCHEMA em {qsch} não é possível criar tabelas.")
    else:
        err = probe_create_table(ctx, cat, sch)
        if err is None:
            add("CREATE_TABLE", True, f"Você pode criar tabelas em {qsch} (teste de criação realizado).")
        elif err.code == "PERMISSION_DENIED":
            add("CREATE_TABLE", False, f"Você não tem o privilégio CREATE TABLE no schema {qsch}. Peça ao owner do "
                                       f"schema: GRANT CREATE TABLE ON SCHEMA {qsch} TO `{me}`.")
        else:
            add("CREATE_TABLE", False, f"Não foi possível criar uma tabela de teste em {qsch}: {err.message}",
                reason=err.code)

    # -- tables
    for intent in tables or []:
        _check_table(ctx, who, cat, sch, intent, add)

    _check_volume(ctx, who, add)
    return done()


def _check_table(ctx: DbContext, who: _Who, cat: str, sch: str, intent: TableIntent, add) -> None:
    tname = validate_sanitized(intent.name, "tabela")
    qt = quote(cat, sch, tname)
    fn = f"{cat}.{sch}.{tname}"
    owner: Optional[str] = None
    try:
        info = ctx.ws.tables.get(fn)
        exists, owner = True, info.owner
    except NotFound:
        exists = False
    except PermissionDenied:
        try:
            exists = bool(ctx.ws.tables.exists(fn).table_exists)
        except Exception:
            exists = True  # most likely exists but hidden; MODIFY check below will flag it
    except Exception as exc:
        raise map_exception(exc, subject=qt) from exc

    if not exists:
        add("TABLE_EXISTS", True, f"A tabela {qt} não existe e será criada.", tname)
        return
    if intent.mode == "fail_if_exists":
        add("TABLE_EXISTS", False, f"A tabela {qt} já existe e o modo escolhido é \"falhar se existir\". "
                                   "Escolha outro nome ou use overwrite/append.", tname)
        return
    add("TABLE_EXISTS", True, f"A tabela {qt} já existe e será " +
        ("substituída (overwrite)." if intent.mode == "overwrite" else "complementada (append)."), tname)

    try:
        privs, partial = _effective(ctx, who, "table", fn)
    except NotFound:
        privs, partial = None, True
    tsec = _Securable("table", fn, owner, privs, partial)
    ok = _has(tsec, who, "MODIFY", "SELECT")
    if ok is False:
        have = sorted(p for p in (privs or set()) if p in ("MODIFY", "SELECT"))
        missing = [p for p in ("MODIFY", "SELECT") if p not in have]
        add("MODIFY_TABLE", False,
            f"Você não tem {' e '.join(missing)} na tabela {qt} (MODIFY e SELECT são necessários para {intent.mode}). "
            f"Peça ao owner da "
            f"tabela{f' ({owner})' if owner else ''}: GRANT MODIFY, SELECT ON TABLE {qt} TO `{who.user}`.", tname)
    else:
        add("MODIFY_TABLE", True, f"Você pode gravar na tabela {qt}." if ok else
            f"Não foi possível confirmar MODIFY/SELECT em {qt}; será validado na gravação.", tname)


def _check_volume(ctx: DbContext, who: _Who, add) -> None:
    try:
        vc, vs, vv = staging_volume()
    except ApiError as exc:
        add("STAGING_VOLUME_WRITE", False, exc.message)
        return
    qv = quote(vc, vs, vv)
    fn = f"{vc}.{vs}.{vv}"
    grant_msg = (f"Peça ao owner do volume: GRANT READ VOLUME, WRITE VOLUME ON VOLUME {qv} TO `{who.user}` "
                 f"(e USE CATALOG/USE SCHEMA em `{vc}`/`{vc}`.`{vs}`).")
    try:
        owner = ctx.ws.volumes.read(fn).owner
    except NotFound:
        add("STAGING_VOLUME_WRITE", False, f"O volume de staging {qv} não existe. Fale com o administrador do app.")
        return
    except Exception:
        owner = None
    try:
        privs, partial = _effective(ctx, who, "volume", fn)
    except NotFound:
        privs, partial = None, True
    vsec = _Securable("volume", fn, owner, privs, partial)
    grants_ok = _has(vsec, who, "READ_VOLUME", "WRITE_VOLUME")
    if grants_ok is False:
        add("STAGING_VOLUME_WRITE", False, f"Você não tem READ VOLUME e WRITE VOLUME no volume de staging {qv}. "
            + grant_msg)
        return
    err = probe_volume_write(ctx)
    if err is None:
        add("STAGING_VOLUME_WRITE", True, f"Você pode gravar no volume de staging {qv} (teste de escrita realizado).")
    elif err.code == "PERMISSION_DENIED":
        add("STAGING_VOLUME_WRITE", False, f"Sem permissão de escrita no volume de staging {qv}. " + grant_msg)
    else:
        add("STAGING_VOLUME_WRITE", False, f"Não foi possível gravar no volume de staging {qv}: {err.message}",
            reason=err.code)


def create_schema(ctx: DbContext, target: Target) -> bool:
    """CREATE SCHEMA IF NOT EXISTS; True if it was created now, False if it already existed."""
    cat = validate_identifier(target.catalog, "catálogo")
    sch = validate_identifier(target.schema_, "schema")
    qsch = quote(cat, sch)
    try:
        ctx.ws.schemas.get(full_name(cat, sch))
        return False
    except NotFound:
        pass
    except Exception:
        pass  # let CREATE decide
    try:
        execute(ctx, f"CREATE SCHEMA IF NOT EXISTS {qsch} COMMENT 'Criado pelo app excel-to-delta'")
    except Exception as exc:
        err = map_exception(exc, subject=qsch)
        if err.code == "PERMISSION_DENIED":
            raise ApiError(403, "PERMISSION_DENIED",
                           f"Você não tem o privilégio CREATE SCHEMA no catálogo {quote(cat)}. Peça ao owner do "
                           f"catálogo: GRANT USE CATALOG, CREATE SCHEMA ON CATALOG {quote(cat)} TO `{ctx.user_name}`.",
                           err.details) from exc
        raise err from exc
    return True
