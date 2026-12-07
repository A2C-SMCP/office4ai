# filename: config.py
# @Time    : 2025/12/18 16:07
# @Author  : JQQ
# @Email   : jqq1716@gmail.com
# @Software: PyCharm

from __future__ import annotations

from typing import Literal

from confz import BaseConfig, CLArgSource, EnvSource
from confz.base_config import BaseConfigMetaclass
from pydantic import Field, field_validator


class MCPServerConfig(BaseConfig, metaclass=BaseConfigMetaclass):
    CONFIG_SOURCES = [
        EnvSource(
            allow_all=True,
            prefix="",
            remap={
                "TRANSPORT": "transport",
                "HOST": "host",
                "PORT": "port",
                "SOCKETIO_PORT": "socketio_port",
                "SOCKETIO_HTTPS_PORT": "socketio_https_port",
            },
        ),
        CLArgSource(
            prefix="",
            remap={
                "transport": "transport",
                "host": "host",
                "port": "port",
                "socketio_port": "socketio_port",
                "socketio_https_port": "socketio_https_port",
                "socketio-port": "socketio_port",
                "socketio-https-port": "socketio_https_port",
            },
        ),
    ]

    transport: Literal["stdio", "sse", "streamable-http"] = Field(default="stdio")
    host: str = Field(default="127.0.0.1")
    port: int = Field(default=8000)
    socketio_port: int | None = Field(default=None)
    socketio_https_port: int | None = Field(default=None)

    @field_validator("port", "socketio_port", "socketio_https_port")
    @classmethod
    def validate_port(cls, v: int | None) -> int | None:
        """验证端口范围 | Validate port range"""
        if v is not None and not 1 <= v <= 65535:
            raise ValueError("Port must be between 1 and 65535")
        return v
