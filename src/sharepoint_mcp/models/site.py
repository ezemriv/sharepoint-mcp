"""SharePoint site and library models."""

from pydantic import BaseModel, Field


class Site(BaseModel):
    """SharePoint site information."""

    id: str = Field(description="Unique site identifier")
    name: str = Field(description="Site display name")
    url: str = Field(description="Site URL")
    description: str | None = Field(default=None, description="Site description")


class Library(BaseModel):
    """Document library in a SharePoint site."""

    id: str = Field(description="Library/drive identifier")
    name: str = Field(description="Library display name")
    web_url: str = Field(description="URL to access library")
    item_count: int = Field(default=0, description="Number of items")
