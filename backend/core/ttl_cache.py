# -*- coding: utf-8 -*-
"""
Cache em memória Thread-Safe com limite estrito de tamanho (LRU) e expiração TTL.
Evita vazamento de memória (OOM em containers de 512 MB) sob alto volume de consultas.
"""

from __future__ import annotations

import copy
import threading
import time
from collections import OrderedDict
from typing import Any, Optional


class BoundedTTLCache:
    """LRU + TTL cache protegido por RLock."""

    def __init__(self, maxsize: int = 256, ttl_seconds: float = 1800.0, copy_values: bool = False):
        self._maxsize = max(8, int(maxsize))
        self._ttl = float(ttl_seconds)
        self._copy = bool(copy_values)
        self._lock = threading.RLock()
        self._data: "OrderedDict[Any, tuple[float, Any]]" = OrderedDict()

    def get(self, key: Any, default: Any = None) -> Any:
        now = time.time()
        with self._lock:
            entry = self._data.get(key)
            if entry is None:
                return default
            ts, val = entry
            if now - ts > self._ttl:
                self._data.pop(key, None)
                return default
            self._data.move_to_end(key)
            return copy.deepcopy(val) if self._copy else val

    def set(self, key: Any, value: Any) -> None:
        now = time.time()
        stored = copy.deepcopy(value) if self._copy else value
        with self._lock:
            if key in self._data:
                self._data.pop(key, None)
            self._data[key] = (now, stored)
            # Evict expired first if over capacity
            if len(self._data) > self._maxsize:
                expired = [k for k, (ts, _) in self._data.items() if now - ts > self._ttl]
                for k in expired:
                    self._data.pop(k, None)
            while len(self._data) > self._maxsize:
                self._data.popitem(last=False)

    def clear(self) -> None:
        with self._lock:
            self._data.clear()

    def __len__(self) -> int:
        with self._lock:
            return len(self._data)
