from datetime import datetime, timezone
from enum import Enum
from typing import Optional
from pydantic import BaseModel, Field


class ConversionMode(str, Enum):
    FAST = "fast"
    AI = "ai"


class AIProvider(str, Enum):
    GEMINI = "gemini"
    OPENAI = "openai"


class JobStatus(str, Enum):
    QUEUED = "queued"
    PROCESSING = "processing"
    DONE = "done"
    ERROR = "error"


class JobStats(BaseModel):
    pages_converted: int = 0
    total_pages: int = 0
    equations_count: int = 0
    figures_cropped: int = 0
    elapsed_seconds: float = 0.0


class JobState(BaseModel):
    job_id: str
    status: JobStatus = JobStatus.QUEUED
    progress: int = Field(default=0, ge=0, le=100)
    message: str = "Queued"
    mode: ConversionMode
    original_filename: str
    output_filename: str
    created_at: datetime = Field(default_factory=lambda: datetime.now(timezone.utc))
    stats: JobStats = Field(default_factory=JobStats)
    error: Optional[str] = None
    warnings: list[str] = Field(default_factory=list)


class JobStatusResponse(BaseModel):
    job_id: str
    status: JobStatus
    progress: int
    message: str
    mode: ConversionMode
    output_filename: str
    stats: JobStats
    error: Optional[str] = None
    warnings: list[str] = Field(default_factory=list)
    download_url: Optional[str] = None


class HealthResponse(BaseModel):
    status: str
    engines: dict[str, bool]
    server_keys: dict[str, bool]
    limits: dict[str, int]
