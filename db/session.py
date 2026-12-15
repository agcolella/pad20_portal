from sqlalchemy.ext.asyncio import AsyncSession, async_sessionmaker, create_async_engine
from config import get_settings

settings = get_settings()

db_url = settings.database_url.strip()
if db_url.startswith("postgres://"):
    db_url = "postgresql+asyncpg://" + db_url[len("postgres://"):]
elif db_url.startswith("postgresql+psycopg://"):
    db_url = "postgresql+asyncpg://" + db_url[len("postgresql+psycopg://"):]
elif db_url.startswith("postgresql://") and "+asyncpg" not in db_url:
    db_url = "postgresql+asyncpg://" + db_url[len("postgresql://"):]

engine = create_async_engine(
    db_url,
    pool_size=10,
    max_overflow=5,
    pool_pre_ping=True,
)

AsyncSessionLocal = async_sessionmaker(
    bind=engine,
    class_=AsyncSession,
    expire_on_commit=False,
)


async def get_db():
    async with AsyncSessionLocal() as session:
        yield session