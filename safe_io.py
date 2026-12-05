"""落地文件的收尾动作。

Windows 上 ``os.replace`` 偶发 ``PermissionError: [WinError 32]``：
刚写完的临时文件常被杀软/索引服务短暂占用。这不是逻辑错误，
重试几百毫秒即可，重试仍失败才真的要报错。
"""
from __future__ import annotations

import os
import time

__all__ = ["replace_with_retry"]


def replace_with_retry(src: str, dst: str, *, attempts: int = 6, delay: float = 0.15) -> None:
    """把 src 原子替换成 dst；被占用时退避重试。"""
    last: PermissionError | None = None
    for idx in range(max(1, attempts)):
        try:
            os.replace(src, dst)
            return
        except PermissionError as exc:
            last = exc
            time.sleep(delay * (idx + 1))
    if last is not None:
        raise last
