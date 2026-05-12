import errno
import json
import logging
import shutil
from pathlib import Path

from fastapi import APIRouter, Depends, HTTPException
from pydantic import BaseModel, Field

from app.gateway.deps import get_config
from app.gateway.path_utils import resolve_thread_virtual_path
from deerflow.agents.lead_agent.prompt import refresh_skills_system_prompt_cache_async
from deerflow.config.app_config import AppConfig
from deerflow.config.extensions_config import ExtensionsConfig, SkillStateConfig, get_extensions_config, reload_extensions_config
from deerflow.skills import Skill, load_skills
from deerflow.skills.installer import SkillAlreadyExistsError, ainstall_skill_from_archive
from deerflow.skills.manager import (
    append_history,
    atomic_write,
    custom_skill_exists,
    ensure_custom_skill_is_editable,
    get_custom_skill_dir,
    get_custom_skill_file,
    get_skill_history_file,
    read_custom_skill_content,
    read_history,
    validate_skill_markdown_content,
)
from deerflow.skills.security_scanner import scan_skill_content
from deerflow.skills.template_parser import parse_template
from deerflow.skills.skill_generator import create_skill_from_content, create_skill_from_template

logger = logging.getLogger(__name__)

router = APIRouter(prefix="/api", tags=["skills"])


class SkillResponse(BaseModel):
    """Response model for skill information."""

    name: str = Field(..., description="Name of the skill")
    description: str = Field(..., description="Description of what the skill does")
    license: str | None = Field(None, description="License information")
    category: str = Field(..., description="Category of the skill (public or custom)")
    enabled: bool = Field(default=True, description="Whether this skill is enabled")


class SkillsListResponse(BaseModel):
    """Response model for listing all skills."""

    skills: list[SkillResponse]


class SkillUpdateRequest(BaseModel):
    """Request model for updating a skill."""

    enabled: bool = Field(..., description="Whether to enable or disable the skill")


class SkillInstallRequest(BaseModel):
    """Request model for installing a skill from a .skill file."""

    thread_id: str = Field(..., description="The thread ID where the .skill file is located")
    path: str = Field(..., description="Virtual path to the .skill file (e.g., mnt/user-data/outputs/my-skill.skill)")


class SkillInstallResponse(BaseModel):
    """Response model for skill installation."""

    success: bool = Field(..., description="Whether the installation was successful")
    skill_name: str = Field(..., description="Name of the installed skill")
    message: str = Field(..., description="Installation result message")


class CustomSkillContentResponse(SkillResponse):
    content: str = Field(..., description="Raw SKILL.md content")


class CustomSkillUpdateRequest(BaseModel):
    content: str = Field(..., description="Replacement SKILL.md content")


class CustomSkillHistoryResponse(BaseModel):
    history: list[dict]


class SkillRollbackRequest(BaseModel):
    history_index: int = Field(default=-1, description="History entry index to restore from, defaulting to the latest change.")


class TemplateConvertRequest(BaseModel):
    content: str = Field(..., description="Markdown template content to convert to a skill")
    skill_name: str | None = Field(None, description="Optional skill name (auto-generated from title if not provided)")
    overwrite: bool = Field(default=False, description="Whether to overwrite existing skill with same name")


class TemplateVariableResponse(BaseModel):
    name: str
    type: str
    required: bool
    description: str


class TemplateSectionResponse(BaseModel):
    title: str
    level: int


class TemplateConvertResponse(BaseModel):
    success: bool = Field(..., description="Whether the conversion was successful")
    skill_name: str = Field(..., description="Name of the created skill")
    skill_dir: str = Field(..., description="Directory where the skill was created")
    variables: list[TemplateVariableResponse] = Field(default_factory=list, description="Extracted variables")
    sections: list[TemplateSectionResponse] = Field(default_factory=list, description="Extracted sections")
    message: str = Field(..., description="Conversion result message")


class TemplatePreviewRequest(BaseModel):
    content: str = Field(..., description="Markdown template content to preview")


class TemplatePreviewResponse(BaseModel):
    title: str = Field(..., description="Extracted title from template")
    description: str = Field(..., description="Extracted description from template")
    suggested_name: str = Field(..., description="Suggested skill name")
    variables: list[TemplateVariableResponse] = Field(default_factory=list, description="Extracted variables")
    sections: list[TemplateSectionResponse] = Field(default_factory=list, description="Extracted sections")


def _skill_to_response(skill: Skill) -> SkillResponse:
    """Convert a Skill object to a SkillResponse."""
    return SkillResponse(
        name=skill.name,
        description=skill.description,
        license=skill.license,
        category=skill.category,
        enabled=skill.enabled,
    )


@router.get(
    "/skills",
    response_model=SkillsListResponse,
    summary="List All Skills",
    description="Retrieve a list of all available skills from both public and custom directories.",
)
async def list_skills(config: AppConfig = Depends(get_config)) -> SkillsListResponse:
    try:
        skills = load_skills(enabled_only=False, app_config=config)
        return SkillsListResponse(skills=[_skill_to_response(skill) for skill in skills])
    except Exception as e:
        logger.error(f"Failed to load skills: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to load skills: {str(e)}")


@router.post(
    "/skills/install",
    response_model=SkillInstallResponse,
    summary="Install Skill",
    description="Install a skill from a .skill file (ZIP archive) located in the thread's user-data directory.",
)
async def install_skill(request: SkillInstallRequest) -> SkillInstallResponse:
    try:
        skill_file_path = resolve_thread_virtual_path(request.thread_id, request.path)
        result = await ainstall_skill_from_archive(skill_file_path)
        await refresh_skills_system_prompt_cache_async()
        return SkillInstallResponse(**result)
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except SkillAlreadyExistsError as e:
        raise HTTPException(status_code=409, detail=str(e))
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Failed to install skill: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to install skill: {str(e)}")


@router.get("/skills/custom", response_model=SkillsListResponse, summary="List Custom Skills")
async def list_custom_skills(config: AppConfig = Depends(get_config)) -> SkillsListResponse:
    try:
        skills = [skill for skill in load_skills(enabled_only=False, app_config=config) if skill.category == "custom"]
        return SkillsListResponse(skills=[_skill_to_response(skill) for skill in skills])
    except Exception as e:
        logger.error("Failed to list custom skills: %s", e, exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to list custom skills: {str(e)}")


@router.get("/skills/custom/{skill_name}", response_model=CustomSkillContentResponse, summary="Get Custom Skill Content")
async def get_custom_skill(skill_name: str, config: AppConfig = Depends(get_config)) -> CustomSkillContentResponse:
    try:
        skill_name = skill_name.replace("\r\n", "").replace("\n", "")
        skills = load_skills(enabled_only=False, app_config=config)
        skill = next((s for s in skills if s.name == skill_name and s.category == "custom"), None)
        if skill is None:
            raise HTTPException(status_code=404, detail=f"Custom skill '{skill_name}' not found")
        return CustomSkillContentResponse(**_skill_to_response(skill).model_dump(), content=read_custom_skill_content(skill_name, app_config=config))
    except HTTPException:
        raise
    except Exception as e:
        logger.error("Failed to get custom skill %s: %s", skill_name, e, exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to get custom skill: {str(e)}")


@router.put("/skills/custom/{skill_name}", response_model=CustomSkillContentResponse, summary="Edit Custom Skill")
async def update_custom_skill(skill_name: str, request: CustomSkillUpdateRequest, config: AppConfig = Depends(get_config)) -> CustomSkillContentResponse:
    try:
        skill_name = skill_name.replace("\r\n", "").replace("\n", "")
        ensure_custom_skill_is_editable(skill_name, app_config=config)
        validate_skill_markdown_content(skill_name, request.content)
        scan = await scan_skill_content(request.content, executable=False, location=f"{skill_name}/SKILL.md", app_config=config)
        if scan.decision == "block":
            raise HTTPException(status_code=400, detail=f"Security scan blocked the edit: {scan.reason}")
        skill_file = get_custom_skill_dir(skill_name, app_config=config) / "SKILL.md"
        prev_content = skill_file.read_text(encoding="utf-8")
        atomic_write(skill_file, request.content)
        append_history(
            skill_name,
            {
                "action": "human_edit",
                "author": "human",
                "thread_id": None,
                "file_path": "SKILL.md",
                "prev_content": prev_content,
                "new_content": request.content,
                "scanner": {"decision": scan.decision, "reason": scan.reason},
            },
            app_config=config,
        )
        await refresh_skills_system_prompt_cache_async()
        return await get_custom_skill(skill_name, config)
    except HTTPException:
        raise
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error("Failed to update custom skill %s: %s", skill_name, e, exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to update custom skill: {str(e)}")


@router.delete("/skills/custom/{skill_name}", summary="Delete Custom Skill")
async def delete_custom_skill(skill_name: str, config: AppConfig = Depends(get_config)) -> dict[str, bool]:
    try:
        skill_name = skill_name.replace("\r\n", "").replace("\n", "")
        ensure_custom_skill_is_editable(skill_name, app_config=config)
        skill_dir = get_custom_skill_dir(skill_name, app_config=config)
        prev_content = read_custom_skill_content(skill_name, app_config=config)
        try:
            append_history(
                skill_name,
                {
                    "action": "human_delete",
                    "author": "human",
                    "thread_id": None,
                    "file_path": "SKILL.md",
                    "prev_content": prev_content,
                    "new_content": None,
                    "scanner": {"decision": "allow", "reason": "Deletion requested."},
                },
                app_config=config,
            )
        except OSError as e:
            if not isinstance(e, PermissionError) and e.errno not in {errno.EACCES, errno.EPERM, errno.EROFS}:
                raise
            logger.warning("Skipping delete history write for custom skill %s due to readonly/permission failure; continuing with skill directory removal: %s", skill_name, e)
        shutil.rmtree(skill_dir)
        await refresh_skills_system_prompt_cache_async()
        return {"success": True}
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error("Failed to delete custom skill %s: %s", skill_name, e, exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to delete custom skill: {str(e)}")


@router.get("/skills/custom/{skill_name}/history", response_model=CustomSkillHistoryResponse, summary="Get Custom Skill History")
async def get_custom_skill_history(skill_name: str, config: AppConfig = Depends(get_config)) -> CustomSkillHistoryResponse:
    try:
        skill_name = skill_name.replace("\r\n", "").replace("\n", "")
        if not custom_skill_exists(skill_name, app_config=config) and not get_skill_history_file(skill_name, app_config=config).exists():
            raise HTTPException(status_code=404, detail=f"Custom skill '{skill_name}' not found")
        return CustomSkillHistoryResponse(history=read_history(skill_name, app_config=config))
    except HTTPException:
        raise
    except Exception as e:
        logger.error("Failed to read history for %s: %s", skill_name, e, exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to read history: {str(e)}")


@router.post("/skills/custom/{skill_name}/rollback", response_model=CustomSkillContentResponse, summary="Rollback Custom Skill")
async def rollback_custom_skill(skill_name: str, request: SkillRollbackRequest, config: AppConfig = Depends(get_config)) -> CustomSkillContentResponse:
    try:
        if not custom_skill_exists(skill_name, app_config=config) and not get_skill_history_file(skill_name, app_config=config).exists():
            raise HTTPException(status_code=404, detail=f"Custom skill '{skill_name}' not found")
        history = read_history(skill_name, app_config=config)
        if not history:
            raise HTTPException(status_code=400, detail=f"Custom skill '{skill_name}' has no history")
        record = history[request.history_index]
        target_content = record.get("prev_content")
        if target_content is None:
            raise HTTPException(status_code=400, detail="Selected history entry has no previous content to roll back to")
        validate_skill_markdown_content(skill_name, target_content)
        scan = await scan_skill_content(target_content, executable=False, location=f"{skill_name}/SKILL.md", app_config=config)
        skill_file = get_custom_skill_file(skill_name, app_config=config)
        current_content = skill_file.read_text(encoding="utf-8") if skill_file.exists() else None
        history_entry = {
            "action": "rollback",
            "author": "human",
            "thread_id": None,
            "file_path": "SKILL.md",
            "prev_content": current_content,
            "new_content": target_content,
            "rollback_from_ts": record.get("ts"),
            "scanner": {"decision": scan.decision, "reason": scan.reason},
        }
        if scan.decision == "block":
            append_history(skill_name, history_entry, app_config=config)
            raise HTTPException(status_code=400, detail=f"Rollback blocked by security scanner: {scan.reason}")
        atomic_write(skill_file, target_content)
        append_history(skill_name, history_entry, app_config=config)
        await refresh_skills_system_prompt_cache_async()
        return await get_custom_skill(skill_name, config)
    except HTTPException:
        raise
    except IndexError:
        raise HTTPException(status_code=400, detail="history_index is out of range")
    except FileNotFoundError as e:
        raise HTTPException(status_code=404, detail=str(e))
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error("Failed to roll back custom skill %s: %s", skill_name, e, exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to roll back custom skill: {str(e)}")


@router.get(
    "/skills/{skill_name}",
    response_model=SkillResponse,
    summary="Get Skill Details",
    description="Retrieve detailed information about a specific skill by its name.",
)
async def get_skill(skill_name: str, config: AppConfig = Depends(get_config)) -> SkillResponse:
    try:
        skill_name = skill_name.replace("\r\n", "").replace("\n", "")
        skills = load_skills(enabled_only=False, app_config=config)
        skill = next((s for s in skills if s.name == skill_name), None)

        if skill is None:
            raise HTTPException(status_code=404, detail=f"Skill '{skill_name}' not found")

        return _skill_to_response(skill)
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Failed to get skill {skill_name}: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to get skill: {str(e)}")


@router.put(
    "/skills/{skill_name}",
    response_model=SkillResponse,
    summary="Update Skill",
    description="Update a skill's enabled status by modifying the extensions_config.json file.",
)
async def update_skill(skill_name: str, request: SkillUpdateRequest, config: AppConfig = Depends(get_config)) -> SkillResponse:
    try:
        skill_name = skill_name.replace("\r\n", "").replace("\n", "")
        skills = load_skills(enabled_only=False, app_config=config)
        skill = next((s for s in skills if s.name == skill_name), None)

        if skill is None:
            raise HTTPException(status_code=404, detail=f"Skill '{skill_name}' not found")

        config_path = ExtensionsConfig.resolve_config_path()
        if config_path is None:
            config_path = Path.cwd().parent / "extensions_config.json"
            logger.info(f"No existing extensions config found. Creating new config at: {config_path}")

        extensions_config = get_extensions_config()
        extensions_config.skills[skill_name] = SkillStateConfig(enabled=request.enabled)

        config_data = {
            "mcpServers": {name: server.model_dump() for name, server in extensions_config.mcp_servers.items()},
            "skills": {name: {"enabled": skill_config.enabled} for name, skill_config in extensions_config.skills.items()},
        }

        with open(config_path, "w", encoding="utf-8") as f:
            json.dump(config_data, f, indent=2)

        logger.info(f"Skills configuration updated and saved to: {config_path}")
        reload_extensions_config()
        await refresh_skills_system_prompt_cache_async()

        skills = load_skills(enabled_only=False, app_config=config)
        updated_skill = next((s for s in skills if s.name == skill_name), None)

        if updated_skill is None:
            raise HTTPException(status_code=500, detail=f"Failed to reload skill '{skill_name}' after update")

        logger.info(f"Skill '{skill_name}' enabled status updated to {request.enabled}")
        return _skill_to_response(updated_skill)

    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Failed to update skill {skill_name}: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to update skill: {str(e)}")


@router.post(
    "/skills/convert-template",
    response_model=TemplateConvertResponse,
    summary="Convert Template to Skill",
    description="Convert a Markdown template to a DeerFlow skill with extracted variables and structure.",
)
async def convert_template_to_skill(request: TemplateConvertRequest, config: AppConfig = Depends(get_config)) -> TemplateConvertResponse:
    try:
        scan = await scan_skill_content(request.content, executable=False, location="template.md", app_config=config)
        if scan.decision == "block":
            raise HTTPException(status_code=400, detail=f"Security scan blocked the template: {scan.reason}")
        result = await create_skill_from_content(
            content=request.content,
            skill_name=request.skill_name,
            overwrite=request.overwrite,
        )
        if result.get("skill_name"):
            append_history(
                result["skill_name"],
                {
                    "action": "template_convert",
                    "author": "human",
                    "thread_id": None,
                    "file_path": "SKILL.md",
                    "scanner": {"decision": scan.decision, "reason": scan.reason},
                },
                app_config=config,
            )
        await refresh_skills_system_prompt_cache_async()
        return TemplateConvertResponse(
            success=result.get("success", False),
            skill_name=result.get("skill_name", ""),
            skill_dir=result.get("skill_dir", ""),
            variables=[
                TemplateVariableResponse(
                    name=v.get("name", ""),
                    type=v.get("type", "string"),
                    required=v.get("required", True),
                    description=v.get("description", ""),
                )
                for v in result.get("variables", [])
            ],
            sections=[
                TemplateSectionResponse(
                    title=s.get("title", ""),
                    level=s.get("level", 1),
                )
                for s in result.get("sections", [])
            ],
            message=result.get("message", ""),
        )
    except HTTPException:
        raise
    except ValueError as e:
        raise HTTPException(status_code=400, detail=str(e))
    except Exception as e:
        logger.error(f"Failed to convert template: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to convert template: {str(e)}")


@router.post(
    "/skills/preview-template",
    response_model=TemplatePreviewResponse,
    summary="Preview Template Conversion",
    description="Preview what a Markdown template would look like when converted to a skill, without actually creating it.",
)
async def preview_template_conversion(request: TemplatePreviewRequest) -> TemplatePreviewResponse:
    try:
        from deerflow.skills.skill_generator import generate_skill_name
        template = parse_template(request.content)
        suggested_name = generate_skill_name(template.title)
        return TemplatePreviewResponse(
            title=template.title,
            description=template.description,
            suggested_name=suggested_name,
            variables=[
                TemplateVariableResponse(
                    name=v.name,
                    type=v.var_type.value,
                    required=v.required,
                    description=v.description,
                )
                for v in template.variables
            ],
            sections=[
                TemplateSectionResponse(
                    title=s.title,
                    level=s.level,
                )
                for s in template.sections
            ],
        )
    except Exception as e:
        logger.error(f"Failed to preview template: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to preview template: {str(e)}")


# ==========================================
# Skill Execution and Workflow Management
# ==========================================

class SkillExecuteRequest(BaseModel):
    """Request model for executing a skill."""
    skill_id: str = Field(..., description="ID of the skill to execute")
    params: dict = Field(default_factory=dict, description="Parameters to pass to the skill")


class SkillExecuteResponse(BaseModel):
    """Response model for skill execution."""
    success: bool
    result: dict | None = None
    error: str | None = None
    output_files: list[str] = Field(default_factory=list)


class WorkflowListResponse(BaseModel):
    """Response model for listing workflows."""
    workflows: list[dict]


class WorkflowCreateRequest(BaseModel):
    """Request model for creating a workflow."""
    name: str
    description: str
    steps: list[dict] = Field(default_factory=list)
    mode: str = Field(default="sequential", description="Execution mode: sequential or parallel")


class WorkflowExecuteRequest(BaseModel):
    """Request model for executing a workflow."""
    workflow_id: str
    params: dict = Field(default_factory=dict, description="Global parameters to pass to all steps")


class ParallelSkillsRequest(BaseModel):
    """Request model for executing multiple skills in parallel."""
    skill_ids: list[str]
    params: dict = Field(default_factory=dict, description="Parameters to pass to all skills")


@router.post("/skills/execute", response_model=SkillExecuteResponse, summary="Execute Skill")
async def execute_skill(request: SkillExecuteRequest, config: AppConfig = Depends(get_config)) -> SkillExecuteResponse:
    try:
        from deerflow.skills.executor import get_skill_executor
        from deerflow.skills.manager import get_skill_manager
        
        skill_manager = get_skill_manager()
        skill_executor = get_skill_executor()
        
        skill = await skill_manager.get_skill_by_id(request.skill_id)
        if not skill:
            raise HTTPException(status_code=404, detail=f"Skill '{request.skill_id}' not found")
        
        result = await skill_executor.execute_skill(skill, request.params)
        
        return SkillExecuteResponse(
            success=result.get("success", False),
            result=result,
            error=result.get("error"),
            output_files=result.get("output_files", []),
        )
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Failed to execute skill: {e}", exc_info=True)
        return SkillExecuteResponse(
            success=False,
            error=str(e),
        )


@router.post("/skills/execute-parallel", summary="Execute Multiple Skills in Parallel")
async def execute_skills_parallel(request: ParallelSkillsRequest, config: AppConfig = Depends(get_config)) -> dict:
    try:
        from deerflow.workflows import get_workflow_engine
        engine = get_workflow_engine()
        
        results = await engine.execute_skills_parallel(request.skill_ids, request.params)
        
        return {
            "success": True,
            "results": results,
        }
    except Exception as e:
        logger.error(f"Failed to execute skills in parallel: {e}", exc_info=True)
        return {
            "success": False,
            "error": str(e),
        }


@router.get("/workflows", response_model=WorkflowListResponse, summary="List Workflows")
async def list_workflows(config: AppConfig = Depends(get_config)) -> WorkflowListResponse:
    try:
        from deerflow.workflows import get_workflow_engine
        engine = get_workflow_engine()
        
        workflows = engine.list_workflows()
        
        return WorkflowListResponse(
            workflows=[
                {
                    "id": w.id,
                    "name": w.name,
                    "description": w.description,
                    "mode": w.mode.name.lower(),
                    "step_count": len(w.steps),
                }
                for w in workflows
            ]
        )
    except Exception as e:
        logger.error(f"Failed to list workflows: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to list workflows: {str(e)}")


@router.post("/workflows", summary="Create Workflow")
async def create_workflow(request: WorkflowCreateRequest, config: AppConfig = Depends(get_config)) -> dict:
    try:
        from deerflow.workflows import get_workflow_engine
        engine = get_workflow_engine()
        
        workflow = engine.create_workflow(
            name=request.name,
            description=request.description,
            steps=request.steps,
            mode=request.mode,
        )
        
        return {
            "success": True,
            "workflow_id": workflow.id,
            "workflow": {
                "id": workflow.id,
                "name": workflow.name,
                "description": workflow.description,
                "mode": workflow.mode.name.lower(),
            },
        }
    except Exception as e:
        logger.error(f"Failed to create workflow: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to create workflow: {str(e)}")


@router.post("/workflows/execute", summary="Execute Workflow")
async def execute_workflow(request: WorkflowExecuteRequest, config: AppConfig = Depends(get_config)) -> dict:
    try:
        from deerflow.workflows import get_workflow_engine
        engine = get_workflow_engine()
        
        workflow = engine.get_workflow(request.workflow_id)
        if not workflow:
            raise HTTPException(status_code=404, detail=f"Workflow '{request.workflow_id}' not found")
        
        execution = await engine.execute_workflow(workflow, request.params)
        
        return {
            "success": True,
            "execution_id": execution.id,
            "status": execution.status.name,
            "outputs": execution.outputs,
        }
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Failed to execute workflow: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to execute workflow: {str(e)}")


@router.get("/workflows/executions/{execution_id}", summary="Get Workflow Execution Status")
async def get_workflow_execution(execution_id: str, config: AppConfig = Depends(get_config)) -> dict:
    try:
        from deerflow.workflows import get_workflow_engine
        engine = get_workflow_engine()
        
        execution = engine.get_execution(execution_id)
        if not execution:
            raise HTTPException(status_code=404, detail=f"Execution '{execution_id}' not found")
        
        return {
            "execution_id": execution.id,
            "workflow_id": execution.workflow_id,
            "status": execution.status.name,
            "start_time": execution.start_time.isoformat() if execution.start_time else None,
            "end_time": execution.end_time.isoformat() if execution.end_time else None,
            "error": execution.error,
            "steps": {
                step_id: {
                    "skill_id": step.skill_id,
                    "status": step.status.name,
                    "error": step.error,
                }
                for step_id, step in execution.steps.items()
            },
            "outputs": execution.outputs,
        }
    except HTTPException:
        raise
    except Exception as e:
        logger.error(f"Failed to get execution: {e}", exc_info=True)
        raise HTTPException(status_code=500, detail=f"Failed to get execution: {str(e)}")
