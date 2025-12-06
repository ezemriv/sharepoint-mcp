"""SharePoint list item models."""

from datetime import datetime
from typing import Any

from pydantic import BaseModel, Field


class ListItem(BaseModel):
    """SharePoint list item."""

    id: str = Field(description="List item identifier")
    fields: dict[str, Any] = Field(description="Item field values")
    created_at: datetime = Field(description="Creation timestamp")
    modified_at: datetime = Field(description="Last modification timestamp")
