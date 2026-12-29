import asyncio
from sqlalchemy import select
from db.session import AsyncSessionLocal
from db.models import UtenteRuolo

# Definisci qui gli utenti da censire nel Back Office
UTENTI_BACKOFFICE = [
    {"fiscal_code": "ISTRUT00A01H501Z", "ruolo": "ISTRUTTORE_TECNICO"},
    {"fiscal_code": "DIRIGT00A01H501Z", "ruolo": "DIRIGENTE_FIRMATARIO"},
    {"fiscal_code": "PROTCL00A01H501Z", "ruolo": "PROTOCOLLISTA"},
    {"fiscal_code": "ADMIN000A01H501Z", "ruolo": "ADMIN_SISTEMA"},
]


async def seed_utenti():
    async with AsyncSessionLocal() as db:
        inseriti = 0
        aggiornati = 0

        for u in UTENTI_BACKOFFICE:
            cf = u["fiscal_code"].upper().strip()
            ruolo = u["ruolo"].upper().strip()

            res = await db.execute(
                select(UtenteRuolo).where(
                    UtenteRuolo.fiscal_code == cf,
                    UtenteRuolo.ruolo == ruolo,
                )
            )
            esistente = res.scalar_one_or_none()

            if esistente:
                if not esistente.attivo:
                    esistente.attivo = True
                    aggiornati += 1
                    print(f"[RIATTIVATO] {cf} -> {ruolo}")
                else:
                    print(f"[GIA PRESENTE] {cf} -> {ruolo}")
            else:
                db.add(UtenteRuolo(fiscal_code=cf, ruolo=ruolo, attivo=True))
                inseriti += 1
                print(f"[INSERITO] {cf} -> {ruolo}")

        await db.commit()
        print(f"\nCompletato: {inseriti} inseriti, {aggiornati} riattivati.")


if __name__ == "__main__":
    asyncio.run(seed_utenti())
