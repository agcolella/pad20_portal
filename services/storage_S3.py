import asyncio
from pathlib import Path
import boto3
from botocore.client import Config
from config import get_settings

settings = get_settings()
LOCAL_FALLBACK_DIR = Path("./storage/s3_fallback").resolve()


class S3StorageService:
    def __init__(self):
        self.use_local_fallback = not bool(settings.s3_endpoint_url) or "minio:9000" in settings.s3_endpoint_url
        if not self.use_local_fallback:
            self.client = boto3.client(
                "s3",
                endpoint_url=settings.s3_endpoint_url,
                aws_access_key_id=settings.s3_access_key,
                aws_secret_access_key=settings.s3_secret_key,
                region_name=settings.s3_region,
                config=Config(signature_version="s3v4"),
            )
            self.bucket = settings.s3_bucket_name
        else:
            LOCAL_FALLBACK_DIR.mkdir(parents=True, exist_ok=True)

    async def put_bytes(self, key: str, data: bytes, content_type: str) -> str:
        if self.use_local_fallback:
            target = LOCAL_FALLBACK_DIR / key
            target.parent.mkdir(parents=True, exist_ok=True)
            target.write_bytes(data)
            return key

        def _upload():
            buckets = [b["Name"] for b in self.client.list_buckets().get("Buckets", [])]
            if self.bucket not in buckets:
                self.client.create_bucket(Bucket=self.bucket)
            self.client.put_object(Bucket=self.bucket, Key=key, Body=data, ContentType=content_type)

        await asyncio.to_thread(_upload)
        return key

    async def get_bytes(self, key: str) -> bytes:
        if self.use_local_fallback:
            return (LOCAL_FALLBACK_DIR / key).read_bytes()

        def _download() -> bytes:
            obj = self.client.get_object(Bucket=self.bucket, Key=key)
            return obj["Body"].read()

        return await asyncio.to_thread(_download)


storage_service = S3StorageService()