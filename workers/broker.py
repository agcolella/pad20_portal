from taskiq import TaskiqScheduler
from taskiq.schedule_sources import LabelScheduleSource
from taskiq_redis import ListQueueBroker, RedisAsyncResultBackend
from config import get_settings

settings = get_settings()

result_backend = RedisAsyncResultBackend(redis_url=settings.redis_url)
broker = ListQueueBroker(url=settings.redis_url).with_result_backend(result_backend)
scheduler = TaskiqScheduler(broker=broker, sources=[LabelScheduleSource(broker)])