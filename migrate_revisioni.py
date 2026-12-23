import asyncio
import os
from sqlalchemy import text
from sqlalchemy.ext.asyncio import create_async_engine

# Legge DATABASE_URL dall'ambiente (es. Render)
RAW_URL = os.getenv("DATABASE_URL", "").strip()
if not RAW_URL:
    raise RuntimeError("Variabile d'ambiente DATABASE_URL non impostata.")

# Converte lo schema se necessario per asyncpg
if RAW_URL.startswith("postgres://"):
    DATABASE_URL = RAW_URL.replace("postgres://", "postgresql+asyncpg://", 1)
elif RAW_URL.startswith("postgresql://") and "+asyncpg" not in RAW_URL:
    DATABASE_URL = RAW_URL.replace("postgresql://", "postgresql+asyncpg://", 1)
else:
    DATABASE_URL = RAW_URL

MIGRATION_STATEMENTS = [
    """
    ALTER TABLE istanze_certificazione
        ADD COLUMN IF NOT EXISTS revisione INTEGER NOT NULL DEFAULT 1,
        ADD COLUMN IF NOT EXISTS storico_protocolli JSONB NOT NULL DEFAULT '[]'::jsonb,
        ADD COLUMN IF NOT EXISTS recalled_at TIMESTAMPTZ NULL
    """,
    """
    ALTER TABLE istanza_allegati
        ADD COLUMN IF NOT EXISTS revisione INTEGER NOT NULL DEFAULT 1
    """,
]

VERIFY_QUERY = """
SELECT table_name, column_name, data_type, column_default
FROM information_schema.columns
WHERE table_name IN ('istanze_certificazione', 'istanza_allegati')
  AND column_name IN ('revisione', 'storico_protocolli', 'recalled_at')
ORDER BY table_name, column_name
"""


async def main() -> None:
    engine = create_async_engine(DATABASE_URL, echo=False)
    try:
        async with engine.begin() as conn:
            for stmt in MIGRATION_STATEMENTS:
                await conn.execute(text(stmt))

            res = await conn.execute(text(VERIFY_QUERY))
            rows = res.mappings().all()

        print("Migrazione completata con successo. Colonne verificate:")
        for r in rows:
            print(
                f"  - {r['table_name']}.{r['column_name']} "
                f"({r['data_type']}, default={r['column_default']})"
            )
    finally:
        await engine.dispose()


if __name__ == "__main__":
    asyncio.run(main())
