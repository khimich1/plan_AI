"""In-web notifications (promise exclusions and later lifecycle events)."""

from __future__ import annotations

from typing import Any

from pydantic import BaseModel, ConfigDict, Field

KIND_KP_GUID_MISSING = "kp_guid_missing"
KIND_KP_CATALOG_PRICE_DEMAND = "kp_catalog_price_demand"
KIND_INVOICE_NUMBER_RECEIVED = "invoice_number_received"


class NotificationItem(BaseModel):
    model_config = ConfigDict(extra="ignore")

    id: int
    kind: str
    payload: dict[str, Any] = Field(default_factory=dict)
    read_at: str | None = None
    created_at: str


class NotificationListResponse(BaseModel):
    items: list[NotificationItem]
    unread_count: int


class NotificationReadResponse(BaseModel):
    id: int
    read_at: str
