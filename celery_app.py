from celery import Celery
from dotenv import load_dotenv
import os

load_dotenv()

broker_url = os.environ.get('CELERY_BROKER_URL', 'redis://127.0.0.1:6379/0')
backend_url = os.environ.get('CELERY_RESULT_BACKEND', 'redis://127.0.0.1:6379/0')

celery = Celery(
    'app',
    backend=backend_url,
    broker=broker_url,
    include=['app'] # Tells Celery to find tasks in app.py
)