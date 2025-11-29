from celery_app import celery

# We use 'threads' which is stable and works with API calls
celery.worker_main(
    argv=[
        'worker',
        '--loglevel=info',
        '-P', 'threads',
        '-c', '10'  # 10 workers
    ]
)