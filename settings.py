"""
배포 환경(Render 등)에서는 환경변수에서 값을 읽고,
로컬 개발 환경에서는 config.py(깃에는 올리지 않는 파일)에서 값을 읽습니다.
"""

import os

_KEYS = [
    "NAVER_CLIENT_ID",
    "NAVER_CLIENT_SECRET",
    "SMTP_SERVER",
    "SMTP_PORT",
    "EMAIL_SENDER",
    "EMAIL_APP_PASSWORD",
    "EMAIL_RECEIVER",
    "ANTHROPIC_API_KEY",
]

for _key in _KEYS:
    globals()[_key] = os.environ.get(_key)

try:
    import config as _local_config
    for _key in _KEYS:
        if globals().get(_key) is None:
            globals()[_key] = getattr(_local_config, _key, None)
except ImportError:
    pass

SMTP_PORT = int(SMTP_PORT) if SMTP_PORT else 587
SMTP_SERVER = SMTP_SERVER or "smtp.gmail.com"
