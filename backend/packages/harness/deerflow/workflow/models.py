"""
Workflow models and types.
"""

from enum import Enum
from dataclasses import dataclass, field
from typing import Dict, Any, List, Optional
from datetime import datetime


class WorkflowStatus(Enum):
    """Status of a workflow execution."""
    PENDING = "pending"
    RUNNING = "running"
    COMPLETED = "completed"
    FAILED = "failed"
    CANCELLED = "cancelled"


class ExecutionMode(Enum):
    """Execution mode for a workflow or step."""
    SEQUENTIAL = "sequential"
    PARALLEL = "parallel"


@dataclass
class WorkflowStepDefinition:
    """Definition of a single workflow step."""
    id: str
    skill_id: str
    name: str
    description: str = ""
    params: Dict[str, Any] = field(default_factory=dict)
    depends_on: List[str] = field(default_factory=list)
    enabled: bool = True


@dataclass
class WorkflowDefinition:
    """Complete definition of a workflow."""
    id: str
    name: str
    description: str
    steps: List[WorkflowStepDefinition]
    execution_mode: ExecutionMode = ExecutionMode.SEQUENTIAL
    tags: List[str] = field(default_factory=list)
    version: str = "1.0.0"


@dataclass
class StepExecutionState:
    """State of a single step execution."""
    step_id: str
    skill_id: str
    status: WorkflowStatus
    started_at: Optional[datetime] = None
    completed_at: Optional[datetime] = None
    result: Optional[Dict[str, Any]] = None
    error: Optional[str] = None
    output_files: List[str] = field(default_factory=list)
