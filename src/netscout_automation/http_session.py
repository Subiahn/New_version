"""NETSCOUT API 호출용 공통 HTTP session helper.

- 같은 설정으로 여러 번 호출할 때 TCP/TLS 연결을 재사용한다.
- 일시적인 장애(연결 실패, 502/503/504)는 짧은 backoff로 자동 재시도한다.
- 인증정보는 session에 저장하지 않고 호출마다 `auth.py` helper로 넘긴다.
"""

from __future__ import annotations

import functools
from typing import Any

import requests
import urllib3
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

RETRY_STATUS_CODES = (502, 503, 504)
DEFAULT_RETRIES = 3
DEFAULT_BACKOFF = 1.0


def build_retry(total: int = DEFAULT_RETRIES, backoff_factor: float = DEFAULT_BACKOFF) -> Retry:
    """조회성 GET/POST(Data API query)에 사용할 재시도 정책을 만든다."""
    return Retry(
        total=total,
        connect=total,
        read=total,
        status=total,
        backoff_factor=backoff_factor,
        status_forcelist=RETRY_STATUS_CODES,
        # Data API query는 조회용 POST이므로 재시도해도 서버 상태가 바뀌지 않는다.
        allowed_methods=frozenset({"GET", "POST"}),
        raise_on_status=False,
        respect_retry_after_header=True,
    )


def build_session(retries: int = DEFAULT_RETRIES, backoff_factor: float = DEFAULT_BACKOFF) -> requests.Session:
    """재시도 adapter가 연결된 requests.Session을 만든다."""
    session = requests.Session()
    adapter = HTTPAdapter(max_retries=build_retry(retries, backoff_factor))
    session.mount("https://", adapter)
    session.mount("http://", adapter)
    return session


@functools.lru_cache(maxsize=8)
def get_session(settings: Any) -> requests.Session:
    """설정별로 재사용할 session을 반환한다. NetscoutSettings는 frozen dataclass라 hash 가능하다."""
    if not getattr(settings, "verify_ssl", True):
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
    return build_session()
