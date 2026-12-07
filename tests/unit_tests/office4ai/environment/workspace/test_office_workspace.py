"""
Test OfficeWorkspace functionality

测试 OfficeWorkspace 的核心功能。
"""

import ssl
from pathlib import Path
from unittest.mock import AsyncMock, MagicMock

import aiohttp
import pytest

from office4ai.certs.generator import generate_ca, generate_server_cert
from office4ai.environment.workspace.base import DocumentStatus, OfficeAction
from office4ai.environment.workspace.office_workspace import OfficeWorkspace, format_wire_error
from office4ai.environment.workspace.socketio.services.connection_manager import (
    connection_manager,
)


class TestFormatWireError:
    """Test format_wire_error() — wire error dict 摊平（issue #82 / oasp#17）"""

    def test_without_details(self) -> None:
        assert format_wire_error({"code": "3009", "message": "Invalid range"}) == "3009: Invalid range"

    def test_with_details(self) -> None:
        result = format_wire_error(
            {"code": "3010", "message": "Not found", "details": {"name": "GhostSheet", "kind": "worksheet"}}
        )
        # 键排序稳定（kind 在 name 前），供 e2e 侧反解析
        assert result == '3010: Not found (details: {"kind": "worksheet", "name": "GhostSheet"})'

    def test_details_chinese_not_escaped(self) -> None:
        result = format_wire_error(
            {"code": "3010", "message": "x", "details": {"kind": "worksheet", "name": "工作表1"}}
        )
        assert "工作表1" in result

    def test_empty_details_omitted(self) -> None:
        """details 为空 dict/None 时不追加后缀"""
        assert format_wire_error({"code": "3009", "message": "x", "details": {}}) == "3009: x"
        assert format_wire_error({"code": "3009", "message": "x", "details": None}) == "3009: x"

    def test_missing_fields_fallback(self) -> None:
        assert format_wire_error({}) == "Unknown: Unknown error"

    def test_run_script_rich_details_survive_intact(self) -> None:
        """run:script 错误的 details（phase/fault/officeCode/stack/logs）整体 JSON 无损透传（issue #87）。"""
        details = {
            "phase": "execute",
            "fault": "GeneralException",
            "officeCode": "GeneralException",
            "stack": "Error: boom\n  at eval",
            "logs": ["step1", "step2"],
        }
        result = format_wire_error({"code": "3004", "message": "Script failed", "details": details})
        # 前缀 code: message + 完整 details JSON（键排序稳定），逐字段可反解析、零裁剪
        assert result.startswith("3004: Script failed (details: ")
        for token in ("phase", "execute", "officeCode", "GeneralException", "step1", "step2"):
            assert token in result


class TestOfficeWorkspace:
    """Test OfficeWorkspace class"""

    @pytest.fixture
    def office_workspace(self) -> OfficeWorkspace:
        """Create OfficeWorkspace instance"""
        return OfficeWorkspace(host="127.0.0.1", port=3000, use_https=False)

    @pytest.fixture
    def connected_session(self, office_workspace: OfficeWorkspace) -> None:
        """Mock a connected Add-In session"""
        # Mock client connection
        connection_manager.register_client(
            socket_id="test_socket_123",
            client_id="client1",
            document_uri="file:///test.docx",
            namespace="/word",
        )
        yield
        # Cleanup
        connection_manager.unregister_client("test_socket_123")

    # ========================================================================
    # Test execute() method
    # ========================================================================

    @pytest.mark.asyncio
    async def test_execute_missing_document_uri(self, office_workspace: OfficeWorkspace) -> None:
        """Test execute() with missing document_uri"""
        action = OfficeAction(
            category="word",
            action_name="get:selectedContent",
            params={},  # Missing document_uri
        )

        result = await office_workspace.execute(action)

        assert result.success is False
        assert "Missing document_uri" in result.error
        assert result.data == {}

    @pytest.mark.asyncio
    async def test_execute_document_not_connected(self, office_workspace: OfficeWorkspace) -> None:
        """Test execute() with disconnected document"""
        action = OfficeAction(
            category="word",
            action_name="get:selectedContent",
            params={"document_uri": "file:///nonexistent.docx"},
        )

        result = await office_workspace.execute(action)

        assert result.success is False
        assert "Document not connected" in result.error
        assert result.data == {}

    @pytest.mark.asyncio
    async def test_execute_success(self, office_workspace: OfficeWorkspace, connected_session: None) -> None:
        """Test successful execute() call"""
        # Mock sio_server.call() to return proper response format
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(
            return_value={
                "requestId": "test_req_001",
                "success": True,
                "data": {"text": "Selected content"},  # Business data wrapped in "data" field
                "timestamp": 1234567890000,
            }
        )

        action = OfficeAction(
            category="word",
            action_name="get:selectedContent",
            params={
                "document_uri": "file:///test.docx",
                "options": {"includeText": True},
            },
        )

        result = await office_workspace.execute(action)

        assert result.success is True
        assert result.data == {"text": "Selected content"}  # Extracted business data
        assert result.error is None

        # Verify sio_server.call was invoked with wrapped request
        office_workspace.sio_server.call.assert_called_once()
        call_args = office_workspace.sio_server.call.call_args
        assert call_args[0][0] == "word:get:selectedContent"  # event name
        assert "requestId" in call_args[0][1]  # wrapped data should have requestId
        assert call_args[0][1]["documentUri"] == "file:///test.docx"

    @pytest.mark.asyncio
    async def test_execute_error_includes_details(
        self, office_workspace: OfficeWorkspace, connected_session: None
    ) -> None:
        """execute() 摊平 wire error 时 details 必须存活（issue #82 / oasp#17）。

        协议规定 details 供双端对齐断言（如 3010 ELEMENT_NOT_FOUND 用
        details.kind 区分 worksheet/table/chart/pivotTable）。若 execute()
        只保留 "code: message"，e2e 无法断言 kind，MCP 工具层的 AI 消费者
        也拿不到可行动的定位信息。
        """
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(
            return_value={
                "requestId": "test_req_002",
                "success": False,
                "error": {
                    "code": "3010",
                    "message": "Worksheet not found",
                    "details": {"kind": "worksheet", "name": "GhostSheet"},
                },
                "timestamp": 1234567890000,
            }
        )

        action = OfficeAction(
            category="excel",
            action_name="get:worksheetInfo",
            params={"document_uri": "file:///test.docx", "worksheet_name": "GhostSheet"},
        )

        result = await office_workspace.execute(action)

        assert result.success is False
        assert "3010" in result.error
        assert "Worksheet not found" in result.error
        # details 必须存活于错误字符串（kind 与回带的标识都可见）
        assert "worksheet" in result.error
        assert "GhostSheet" in result.error

    @pytest.mark.asyncio
    async def test_execute_error_without_details(
        self, office_workspace: OfficeWorkspace, connected_session: None
    ) -> None:
        """无 details 的 wire error 保持 "code: message" 形态，不追加噪音。"""
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(
            return_value={
                "requestId": "test_req_003",
                "success": False,
                "error": {"code": "3009", "message": "Invalid range address"},
                "timestamp": 1234567890000,
            }
        )

        action = OfficeAction(
            category="excel",
            action_name="get:range",
            params={"document_uri": "file:///test.docx", "address": "ZZZZ99999999"},
        )

        result = await office_workspace.execute(action)

        assert result.success is False
        assert result.error == "3009: Invalid range address"

    # ========================================================================
    # Test get_document_status() method
    # ========================================================================

    def test_get_document_status_connected(self, office_workspace: OfficeWorkspace, connected_session: None) -> None:
        """Test get_document_status() returns CONNECTED for active document"""
        status = office_workspace.get_document_status("file:///test.docx")
        assert status == DocumentStatus.CONNECTED

    def test_get_document_status_disconnected(self, office_workspace: OfficeWorkspace) -> None:
        """Test get_document_status() returns DISCONNECTED for non-existent document"""
        status = office_workspace.get_document_status("file:///nonexistent.docx")
        assert status == DocumentStatus.DISCONNECTED

    # ========================================================================
    # Test emit_to_document() method
    # ========================================================================

    @pytest.mark.asyncio
    async def test_emit_to_document_no_socket(self, office_workspace: OfficeWorkspace) -> None:
        """Test emit_to_document() raises ValueError when socket not found"""
        office_workspace.sio_server = MagicMock()

        with pytest.raises(ValueError, match="No socket found for document"):
            await office_workspace.emit_to_document(
                "file:///nonexistent.docx",
                "word:test:event",
                {},
            )

    @pytest.mark.asyncio
    async def test_emit_to_document_success(self, office_workspace: OfficeWorkspace, connected_session: None) -> None:
        """Test successful emit_to_document() call"""
        # Mock sio_server
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(return_value={"result": "success"})

        # Use a registered event (word:get:selectedContent is registered in DTOs)
        result = await office_workspace.emit_to_document(
            "file:///test.docx",
            "word:get:selectedContent",
            {"options": {"includeText": True}},
        )

        assert result == {"result": "success"}

        # Verify call was made correctly
        office_workspace.sio_server.call.assert_called_once()
        call_args = office_workspace.sio_server.call.call_args
        assert call_args[0][0] == "word:get:selectedContent"
        assert "requestId" in call_args[0][1]  # Request should be wrapped
        assert call_args[1]["to"] == "test_socket_123"
        assert call_args[1]["namespace"] == "/word"

    # ========================================================================
    # Test request wrapping
    # ========================================================================

    @pytest.mark.asyncio
    async def test_request_wrapping_in_execute(
        self, office_workspace: OfficeWorkspace, connected_session: None
    ) -> None:
        """Test that business params are wrapped into BaseRequest format"""
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(return_value={})

        action = OfficeAction(
            category="word",
            action_name="insert:text",
            params={
                "document_uri": "file:///test.docx",
                "text": "Hello World",
                "location": "Cursor",
            },
        )

        await office_workspace.execute(action)

        # Verify wrapped request
        call_args = office_workspace.sio_server.call.call_args
        wrapped_data = call_args[0][1]

        # Should have BaseRequest fields
        assert "requestId" in wrapped_data
        assert "documentUri" in wrapped_data
        assert wrapped_data["documentUri"] == "file:///test.docx"
        assert "timestamp" in wrapped_data

        # Should have business params
        assert wrapped_data.get("text") == "Hello World"
        assert wrapped_data.get("location") == "Cursor"

    # ========================================================================
    # Test server lifecycle
    # ========================================================================

    def test_initial_state(self, office_workspace: OfficeWorkspace) -> None:
        """Test initial workspace state"""
        assert office_workspace.is_running is False
        assert office_workspace.sio_server is None
        assert office_workspace.app is None

    @pytest.mark.asyncio
    async def test_start_stop(self, office_workspace: OfficeWorkspace) -> None:
        """Test starting and stopping the workspace"""
        await office_workspace.start()
        assert office_workspace.is_running is True
        assert office_workspace.sio_server is not None

        await office_workspace.stop()
        assert office_workspace.is_running is False

    @pytest.mark.asyncio
    async def test_explicit_https_listener_without_http(self, tmp_path: Path, unused_tcp_port: int) -> None:
        ca_certificate, ca_key = generate_ca(tmp_path)
        generate_server_cert(tmp_path, ca_certificate, ca_key)
        ssl_context = ssl.create_default_context(cafile=str(tmp_path / "ca.pem"))
        workspace = OfficeWorkspace(port=None, https_port=unused_tcp_port, cert_dir=tmp_path)

        await workspace.start()
        try:
            async with aiohttp.ClientSession() as session:
                async with session.get(f"https://127.0.0.1:{unused_tcp_port}/health", ssl=ssl_context) as response:
                    assert response.status == 200
                    assert (await response.json())["status"] == "ok"
        finally:
            await workspace.stop()

    # ========================================================================
    # Test utility methods
    # ========================================================================

    def test_get_connected_documents(self, office_workspace: OfficeWorkspace, connected_session: None) -> None:
        """Test get_connected_documents() returns list of connected documents"""
        documents = office_workspace.get_connected_documents()
        assert len(documents) == 1
        assert "file:///test.docx" in documents

    @pytest.mark.asyncio
    async def test_wait_for_addin_connection_timeout(self, office_workspace: OfficeWorkspace) -> None:
        """Test wait_for_addin_connection() returns False on timeout"""
        result = await office_workspace.wait_for_addin_connection(timeout=0.5)
        assert result is False

    @pytest.mark.asyncio
    async def test_wait_for_addin_connection_success(
        self, office_workspace: OfficeWorkspace, connected_session: None
    ) -> None:
        """Test wait_for_addin_connection() returns True when already connected"""
        result = await office_workspace.wait_for_addin_connection(timeout=0.5)
        assert result is True


class TestServerTimeoutOverride:
    """per-call ack 超时覆写（issue #87）：长脚本类事件不用全局 30s，用派生的 server_timeout。"""

    @pytest.fixture
    def office_workspace(self) -> OfficeWorkspace:
        return OfficeWorkspace(host="127.0.0.1", port=3000, use_https=False)

    @pytest.fixture
    def connected_word(self, office_workspace: OfficeWorkspace) -> None:
        connection_manager.register_client(
            socket_id="ts_run_script",
            client_id="c_run",
            document_uri="file:///rs.docx",
            namespace="/word",
        )
        yield
        connection_manager.unregister_client("ts_run_script")

    @pytest.mark.asyncio
    async def test_emit_default_timeout_uses_config(
        self, office_workspace: OfficeWorkspace, connected_word: None
    ) -> None:
        """未传 timeout_ms → 用全局默认 request_timeout（30000ms → 30s）。"""
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(return_value={"success": True})

        await office_workspace.emit_to_document("file:///rs.docx", "word:get:selectedContent", {"options": {}})
        assert office_workspace.sio_server.call.call_args[1]["timeout"] == 30

    @pytest.mark.asyncio
    async def test_emit_override_applied_to_sio_call(
        self, office_workspace: OfficeWorkspace, connected_word: None
    ) -> None:
        """传 timeout_ms（毫秒）→ sio.call 的 ack 超时按秒覆写。"""
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(return_value={"success": True})

        await office_workspace.emit_to_document(
            "file:///rs.docx",
            "word:run:script",
            {"script": "return 1;"},
            timeout_ms=130000,
        )
        assert office_workspace.sio_server.call.call_args[1]["timeout"] == 130

    @pytest.mark.asyncio
    async def test_execute_threads_action_server_timeout(
        self, office_workspace: OfficeWorkspace, connected_word: None
    ) -> None:
        """execute() 把 OfficeAction.server_timeout_ms 透到 emit_to_document → sio.call。"""
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(return_value={"success": True, "data": {}})

        action = OfficeAction(
            category="word",
            action_name="run:script",
            params={"document_uri": "file:///rs.docx", "script": "return 1;"},
            server_timeout_ms=70000,
        )
        await office_workspace.execute(action)
        assert office_workspace.sio_server.call.call_args[1]["timeout"] == 70

    @pytest.mark.asyncio
    async def test_sub_second_override_floored_to_one(
        self, office_workspace: OfficeWorkspace, connected_word: None
    ) -> None:
        """亚秒覆写下限保护为 1s（避免整除成 0 被 socketio 解读为无限等待）。"""
        office_workspace.sio_server = MagicMock()
        office_workspace.sio_server.call = AsyncMock(return_value={"success": True})

        await office_workspace.emit_to_document("file:///rs.docx", "word:run:script", {"script": "s"}, timeout_ms=500)
        assert office_workspace.sio_server.call.call_args[1]["timeout"] == 1
