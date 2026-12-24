from typing import Any, Dict, List
from fastapi import Depends, HTTPException, Request
from sqlalchemy import select
from sqlalchemy.ext.asyncio import AsyncSession

from db.models import Organizzazione, UtenteRuolo
from db.session import get_db


async def resolve_user_context(
    session_payload: Dict[str, Any],
    db: AsyncSession = Depends(get_db),
) -> Dict[str, Any]:
    """Arricchisce la sessione AgID Login OIDC con ruoli RBAC e organizzazioni associate."""
    cf = (session_payload.get("fiscal_code") or "").upper().strip()
    if not cf:
        raise HTTPException(status_code=401, detail="Codice Fiscale assente nella sessione OIDC.")

    # 1. Ruoli espliciti censiti a DB (istruttori AgID, protocollisti, dirigenti, delegati)
    res_roles = await db.execute(
        select(UtenteRuolo).where(UtenteRuolo.fiscal_code == cf, UtenteRuolo.attivo.is_(True))
    )
    role_rows = res_roles.scalars().all()
    roles = {r.ruolo for r in role_rows}
    org_ids = {str(r.organizzazione_id) for r in role_rows if r.organizzazione_id}

    # 2. Organizzazioni in cui il soggetto è Rappresentante Legale
    res_orgs = await db.execute(
        select(Organizzazione).where(Organizzazione.cf_rappresentante_legale == cf)
    )
    for org in res_orgs.scalars().all():
        roles.add("DICHIARANTE")
        org_ids.add(str(org.id))

    # 3. Se la sessione è in modalità demo, preserva i ruoli già assegnati nel cookie firmato
    if session_payload.get("mode") == "AGID_LOGIN_DEMO":
        for r in session_payload.get("roles") or []:
            if r:
                roles.add(r)

    if not roles:
        # Utente autenticato SPID/CIE non ancora associato: può accreditare un nuovo ente
        roles.add("DICHIARANTE")

    session_payload["roles"] = sorted(roles)
    session_payload["organizzazione_ids"] = sorted(org_ids)

    if not roles:
        # Utente autenticato SPID/CIE non ancora associato: può accreditare un nuovo ente
        roles.add("DICHIARANTE")

    session_payload["roles"] = sorted(roles)
    session_payload["organizzazione_ids"] = sorted(org_ids)
    return session_payload


def require_roles(*allowed_roles: str):
    async def _dependency(
        request: Request,
        db: AsyncSession = Depends(get_db),
    ) -> Dict[str, Any]:
        # Import lazy per evitare dipendenza circolare con app.py
        from app import require_agid_session

        base_session = require_agid_session(request)
        enriched = await resolve_user_context(base_session, db)
        user_roles = set(enriched.get("roles", []))
        if not user_roles.intersection(allowed_roles) and "ADMIN_SISTEMA" not in user_roles:
            raise HTTPException(
                status_code=403,
                detail=f"Accesso negato: richiesti ruoli {list(allowed_roles)}.",
            )
        return enriched

    return _dependency