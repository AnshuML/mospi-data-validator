"""MoSPI eSankhyiki MCP and REST API client for PLFS statistical data."""

from __future__ import annotations

import json
from typing import Any, Optional

import httpx

from mospi_validator.models import PLFSRecord

DEFAULT_MCP_URL = "https://mcp.mospi.gov.in/mcp"
DEFAULT_REST_URL = "https://api.mospi.gov.in/api/plfs/getData"


def _parse_float(raw: Any) -> Optional[float]:
    if raw is None:
        return None
    text = str(raw).strip()
    if not text or text in {"-", "--", "NA", "N/A", "*"}:
        return None
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


def _row_to_record(row: dict[str, Any], source_label: str) -> PLFSRecord:
    raw_val = "" if row.get("value") is None else str(row.get("value"))
    return PLFSRecord(
        indicator=str(row.get("indicator") or ""),
        frequency=str(row.get("frequency") or ""),
        year=str(row.get("year") or ""),
        month=str(row.get("month") or ""),
        quarter=str(row.get("quarter") or ""),
        state=str(row.get("state") or "All India"),
        sector=str(row.get("sector") or ""),
        age_group=str(row.get("AgeGroup") or row.get("age_group") or ""),
        gender=str(row.get("gender") or ""),
        weekly_status=str(row.get("weekly_status") or ""),
        religion=str(row.get("religion") or ""),
        social_group=str(row.get("socialGroup") or row.get("social_group") or ""),
        education=str(row.get("General_Education") or row.get("education") or ""),
        value=_parse_float(row.get("value")),
        raw_value=raw_val,
        source_ref=source_label,
    )


class MoSPIMCPClient:
    """Client for the official MoSPI MCP Streamable HTTP server and PLFS REST API."""

    def __init__(
        self,
        mcp_url: str = DEFAULT_MCP_URL,
        rest_url: str = DEFAULT_REST_URL,
        timeout: float = 30.0,
    ) -> None:
        self.mcp_url = mcp_url
        self.rest_url = rest_url
        self._client = httpx.Client(timeout=timeout)
        self._req_id = 0

    def close(self) -> None:
        self._client.close()

    def __enter__(self) -> "MoSPIMCPClient":
        return self

    def __exit__(self, *_: object) -> None:
        self.close()

    def _next_id(self) -> int:
        self._req_id += 1
        return self._req_id

    @staticmethod
    def _decode_mcp_response(body_text: str) -> dict[str, Any]:
        """Decode either SSE (`event: message` / `data: ...`) or plain JSON-RPC."""
        stripped = body_text.strip()
        if stripped.startswith("{"):
            return json.loads(stripped)

        messages: list[dict[str, Any]] = []
        for line in body_text.splitlines():
            if line.startswith("data: "):
                payload = line[6:].strip()
                if payload:
                    messages.append(json.loads(payload))
        if not messages:
            raise ValueError(f"Empty or unrecognized MCP response: {body_text[:200]}")
        return messages[-1]

    def call_tool(self, tool_name: str, arguments: dict[str, Any]) -> dict[str, Any]:
        """Invoke an MCP tool on `https://mcp.mospi.gov.in/mcp` and return its structured JSON."""
        payload = {
            "jsonrpc": "2.0",
            "id": self._next_id(),
            "method": "tools/call",
            "params": {"name": tool_name, "arguments": arguments},
        }
        resp = self._client.post(
            self.mcp_url,
            headers={
                "Content-Type": "application/json",
                "Accept": "application/json, text/event-stream",
            },
            json=payload,
        )
        resp.raise_for_status()
        rpc = self._decode_mcp_response(resp.text)
        if "error" in rpc:
            raise RuntimeError(f"MCP error on {tool_name}: {rpc['error']}")

        result = rpc.get("result", {})
        if "structuredContent" in result and isinstance(result["structuredContent"], dict):
            return result["structuredContent"]

        for item in result.get("content", []):
            if item.get("type") == "text":
                return json.loads(item["text"])
        return result

    def list_datasets(self, user_query: str = "List datasets") -> dict[str, Any]:
        return self.call_tool("list_datasets", {"user_query": user_query})

    def get_indicators(
        self,
        dataset: str = "PLFS",
        frequency_code: Optional[int] = None,
        user_query: str = "Fetch PLFS indicators",
    ) -> dict[str, Any]:
        args: dict[str, Any] = {"dataset": dataset, "user_query": user_query}
        if frequency_code is not None:
            args["frequency_code"] = frequency_code
        return self.call_tool("get_indicators", args)

    def get_metadata(
        self,
        indicator_code: int,
        frequency_code: int,
        dataset: str = "PLFS",
        user_query: str = "Fetch PLFS metadata",
    ) -> dict[str, Any]:
        return self.call_tool(
            "get_metadata",
            {
                "dataset": dataset,
                "indicator_code": indicator_code,
                "frequency_code": frequency_code,
                "user_query": user_query,
            },
        )

    def fetch_plfs_records(
        self,
        indicator_code: int,
        frequency_code: int,
        filters: Optional[dict[str, Any]] = None,
        use_mcp: bool = True,
        limit: int = 100,
        max_pages: int = 300,
    ) -> list[PLFSRecord]:
        """Fetch all paginated PLFS records via MCP (`get_data`) or REST API."""
        base_filters: dict[str, Any] = {
            "indicator_code": indicator_code,
            "frequency_code": frequency_code,
            "limit": limit,
        }
        if filters:
            base_filters.update(filters)
        # Ensure multi-year sheets don't get silently truncated to the latest year by MCP.
        if use_mcp and "year" not in base_filters:
            base_filters["year"] = "all"

        records: list[PLFSRecord] = []
        page = 1
        total_pages = 1
        source_tag = "MoSPI MCP" if use_mcp else "MoSPI REST API"

        while page <= total_pages and page <= max_pages:
            page_filters = {**base_filters, "page": page}
            if use_mcp:
                payload = self.call_tool(
                    "get_data",
                    {
                        "dataset": "PLFS",
                        "filters": page_filters,
                        "user_query": f"Validate PLFS indicator={indicator_code} freq={frequency_code}",
                    },
                )
            else:
                resp = self._client.get(self.rest_url, params=page_filters)
                resp.raise_for_status()
                payload = resp.json()

            if not payload.get("statusCode", True):
                raise RuntimeError(f"{source_tag} returned failure on page {page}: {payload}")

            rows = payload.get("data") or []
            for row in rows:
                records.append(_row_to_record(row, f"{source_tag} p.{page}"))

            meta = payload.get("meta_data") or {}
            total_pages = int(meta.get("totalPages") or 1)
            if not rows:
                break
            page += 1

        return records
