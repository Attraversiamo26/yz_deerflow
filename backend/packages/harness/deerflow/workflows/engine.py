"""
Workflow execution engine.
Handles executing sequences or parallel sets of skills.
"""

import asyncio
import json
import uuid
import logging
from dataclasses import dataclass, field
from datetime import datetime
from enum import Enum, auto
from pathlib import Path
from typing import Any, Dict, List, Optional, Callable, Set, Awaitable

from deerflow.skills.manager import get_skill_manager
from deerflow.skills.executor import get_skill_executor


logger = logging.getLogger(__name__)


class WorkflowStatus(Enum):
    """Status of a workflow execution."""
    PENDING = auto()
    RUNNING = auto()
    SUCCESS = auto()
    FAILED = auto()
    CANCELLED = auto()


class StepStatus(Enum):
    """Status of a workflow step."""
    PENDING = auto()
    RUNNING = auto()
    SUCCESS = auto()
    FAILED = auto()
    SKIPPED = auto()


class ExecutionMode(Enum):
    """Execution mode for workflow steps."""
    SEQUENTIAL = auto()
    PARALLEL = auto()


@dataclass
class WorkflowStep:
    """A single step in a workflow."""
    skill_id: str
    params: Dict[str, Any] = field(default_factory=dict)
    condition: Optional[Callable[[Dict[str, Any]], bool]] = None
    depends_on: Optional[List[str]] = None
    status: StepStatus = StepStatus.PENDING
    result: Optional[Dict[str, Any]] = None
    error: Optional[str] = None
    start_time: Optional[datetime] = None
    end_time: Optional[datetime] = None


@dataclass
class Workflow:
    """A workflow definition."""
    id: str
    name: str
    description: str
    steps: List[WorkflowStep] = field(default_factory=list)
    mode: ExecutionMode = ExecutionMode.SEQUENTIAL
    metadata: Dict[str, Any] = field(default_factory=dict)


@dataclass
class WorkflowExecution:
    """An instance of a workflow execution."""
    id: str
    workflow_id: str
    status: WorkflowStatus
    steps: Dict[str, WorkflowStep] = field(default_factory=dict)
    start_time: Optional[datetime] = None
    end_time: Optional[datetime] = None
    error: Optional[str] = None
    outputs: Dict[str, Any] = field(default_factory=dict)


class WorkflowEngine:
    """Engine for executing workflows."""
    
    def __init__(self):
        self.executions: Dict[str, WorkflowExecution] = {}
        self.workflows: Dict[str, Workflow] = {}
        self._register_default_workflows()
    
    def _register_default_workflows(self):
        """Register default express logistics analysis workflows."""
        # Full route analysis workflow
        full_analysis = Workflow(
            id="full-route-analysis",
            name="完整线路分析",
            description="执行完整的五环节分析，包括线路全景、各环节分析和机构下钻",
            steps=[],
            mode=ExecutionMode.SEQUENTIAL,
        )
        self.workflows["full-route-analysis"] = full_analysis
        
        # Quick diagnosis workflow (parallel)
        quick_diagnosis = Workflow(
            id="quick-diagnosis",
            name="快速诊断",
            description="同时执行各环节分析，快速找出问题",
            steps=[],
            mode=ExecutionMode.PARALLEL,
        )
        self.workflows["quick-diagnosis"] = quick_diagnosis
    
    def create_workflow(
        self,
        name: str,
        description: str,
        steps: Optional[List[Dict[str, Any]]] = None,
        mode: str = "sequential",
    ) -> Workflow:
        """
        Create a new workflow.
        
        Args:
            name: Workflow name
            description: Workflow description
            steps: List of step definitions
            mode: Execution mode ("sequential" or "parallel")
            
        Returns:
            Created workflow
        """
        workflow_id = f"workflow-{uuid.uuid4().hex[:8]}"
        
        workflow_steps = []
        if steps:
            for step_def in steps:
                step = WorkflowStep(
                    skill_id=step_def["skill_id"],
                    params=step_def.get("params", {}),
                    depends_on=step_def.get("depends_on"),
                )
                workflow_steps.append(step)
        
        workflow = Workflow(
            id=workflow_id,
            name=name,
            description=description,
            steps=workflow_steps,
            mode=ExecutionMode.SEQUENTIAL if mode == "sequential" else ExecutionMode.PARALLEL,
        )
        
        self.workflows[workflow_id] = workflow
        return workflow
    
    async def execute_workflow(
        self,
        workflow: Workflow,
        global_params: Optional[Dict[str, Any]] = None,
    ) -> WorkflowExecution:
        """
        Execute a workflow.
        
        Args:
            workflow: The workflow to execute
            global_params: Optional global parameters to merge into all step params
            
        Returns:
            Workflow execution
        """
        execution_id = f"exec-{uuid.uuid4().hex[:12]}"
        
        # Create execution object
        execution = WorkflowExecution(
            id=execution_id,
            workflow_id=workflow.id,
            status=WorkflowStatus.PENDING,
            start_time=datetime.now(),
        )
        
        # Initialize steps
        for i, step in enumerate(workflow.steps):
            step_id = f"step-{i}"
            execution.steps[step_id] = WorkflowStep(
                skill_id=step.skill_id,
                params={**step.params, **(global_params or {})},
                condition=step.condition,
                depends_on=step.depends_on,
            )
        
        self.executions[execution_id] = execution
        
        # Execute the workflow
        try:
            execution.status = WorkflowStatus.RUNNING
            
            if workflow.mode == ExecutionMode.PARALLEL:
                await self._execute_parallel(execution)
            else:
                await self._execute_sequential(execution)
            
            execution.status = WorkflowStatus.SUCCESS
            
        except Exception as e:
            logger.error(f"Workflow execution failed: {e}")
            execution.status = WorkflowStatus.FAILED
            execution.error = str(e)
            
        finally:
            execution.end_time = datetime.now()
        
        return execution
    
    async def _execute_sequential(self, execution: WorkflowExecution):
        """Execute workflow steps in sequence."""
        skill_manager = get_skill_manager()
        skill_executor = get_skill_executor()
        
        for step_id, step in execution.steps.items():
            # Check condition
            if step.condition and not step.condition(execution.outputs):
                step.status = StepStatus.SKIPPED
                continue
            
            # Execute step
            step.status = StepStatus.RUNNING
            step.start_time = datetime.now()
            
            try:
                # Load skill
                skill = await skill_manager.get_skill_by_id(step.skill_id)
                if not skill:
                    raise ValueError(f"Skill not found: {step.skill_id}")
                
                # Merge previous outputs into params
                step_params = {**step.params, "previous_outputs": execution.outputs}
                
                # Execute skill
                result = await skill_executor.execute_skill(skill, step_params)
                
                step.result = result
                step.status = StepStatus.SUCCESS
                execution.outputs[step_id] = result
                
            except Exception as e:
                step.error = str(e)
                step.status = StepStatus.FAILED
                raise
            finally:
                step.end_time = datetime.now()
    
    async def _execute_parallel(self, execution: WorkflowExecution):
        """Execute workflow steps in parallel."""
        skill_manager = get_skill_manager()
        skill_executor = get_skill_executor()
        
        async def execute_step(step_id: str, step: WorkflowStep):
            step.status = StepStatus.RUNNING
            step.start_time = datetime.now()
            
            try:
                skill = await skill_manager.get_skill_by_id(step.skill_id)
                if not skill:
                    raise ValueError(f"Skill not found: {step.skill_id}")
                
                result = await skill_executor.execute_skill(skill, step.params)
                step.result = result
                step.status = StepStatus.SUCCESS
                execution.outputs[step_id] = result
                
            except Exception as e:
                step.error = str(e)
                step.status = StepStatus.FAILED
            finally:
                step.end_time = datetime.now()
        
        # Run all steps concurrently
        tasks = [
            execute_step(step_id, step)
            for step_id, step in execution.steps.items()
        ]
        await asyncio.gather(*tasks, return_exceptions=True)
        
        # Check if any step failed
        failed = any(
            step.status == StepStatus.FAILED
            for step in execution.steps.values()
        )
        if failed:
            execution.error = "One or more steps failed"
    
    async def execute_skills_parallel(
        self,
        skill_ids: List[str],
        params: Dict[str, Any],
    ) -> Dict[str, Any]:
        """
        Execute multiple skills in parallel.
        
        Args:
            skill_ids: List of skill IDs to execute
            params: Parameters to pass to all skills
            
        Returns:
            Results by skill ID
        """
        skill_manager = get_skill_manager()
        skill_executor = get_skill_executor()
        
        async def execute_single(skill_id: str):
            try:
                skill = await skill_manager.get_skill_by_id(skill_id)
                if not skill:
                    return {"success": False, "error": "Skill not found"}
                return await skill_executor.execute_skill(skill, params)
            except Exception as e:
                return {"success": False, "error": str(e)}
        
        tasks = [execute_single(skill_id) for skill_id in skill_ids]
        results = await asyncio.gather(*tasks)
        
        return dict(zip(skill_ids, results))
    
    def get_execution(self, execution_id: str) -> Optional[WorkflowExecution]:
        """Get an execution by ID."""
        return self.executions.get(execution_id)
    
    def list_workflows(self) -> List[Workflow]:
        """List all registered workflows."""
        return list(self.workflows.values())
    
    def get_workflow(self, workflow_id: str) -> Optional[Workflow]:
        """Get a workflow by ID."""
        return self.workflows.get(workflow_id)


# Global engine instance
_engine: Optional[WorkflowEngine] = None


def get_workflow_engine() -> WorkflowEngine:
    """Get the global workflow engine."""
    global _engine
    if _engine is None:
        _engine = WorkflowEngine()
    return _engine
