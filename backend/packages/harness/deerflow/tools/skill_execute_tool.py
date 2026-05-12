"""
Tool for executing skills.
This tool enables execution of custom skills within the DeerFlow system.
"""

from __future__ import annotations

import json
import logging
from pathlib import Path
from typing import Annotated, Any

from langchain.tools import InjectedToolCallId, ToolRuntime, tool
from langchain_core.messages import ToolMessage
from langgraph.typing import ContextT
from langgraph.types import Command

from deerflow.agents.thread_state import ThreadState
from deerflow.skills.executor import get_skill_executor
from deerflow.skills.loader import load_skills

logger = logging.getLogger(__name__)


async def _skill_execute_impl(
    runtime: ToolRuntime[ContextT, ThreadState],
    skill_id: str,
    params: str | None = None,
) -> dict[str, Any]:
    """Execute a skill by ID with optional parameters.
    
    Args:
        skill_id: The ID of the skill to execute
        params: Optional JSON string of parameters to pass to the skill
    
    Returns:
        Execution result as a dictionary
    """
    logger.info(f"skill_execute tool called with skill_id='{skill_id}', params='{params}'")
    
    skill_executor = get_skill_executor()
    
    parsed_params = {}
    if params:
        try:
            parsed_params = json.loads(params)
            logger.info(f"Parsed params: {parsed_params}")
        except Exception as e:
            logger.error(f"Error parsing params: {e}")
            return {
                "success": False,
                "error": f"Error parsing params: {str(e)}",
            }
    
    skills = load_skills()
    logger.info(f"Loaded {len(skills)} skills")
    
    skill = next((s for s in skills if s.name == skill_id), None)
    
    if not skill:
        available_skills = [s.name for s in skills]
        logger.warning(f"Skill '{skill_id}' not found. Available: {available_skills}")
        return {
            "success": False,
            "error": f"Skill '{skill_id}' not found. Available skills: {available_skills}",
            "available_skills": available_skills,
        }
    
    logger.info(f"Found skill: {skill.name} at {skill.skill_dir}")
    
    try:
        result = await skill_executor.execute_skill(skill, parsed_params)
        logger.info(f"Skill execution result: success={result.get('success')}")
        return result
    except Exception as e:
        logger.error(f"Error executing skill: {e}", exc_info=True)
        return {
            "success": False,
            "error": f"Error executing skill: {str(e)}",
        }


@tool("skill_execute", parse_docstring=True)
async def skill_execute_tool(
    runtime: ToolRuntime[ContextT, ThreadState],
    skill_id: str,
    params: str | None = None,
    tool_call_id: Annotated[str, InjectedToolCallId] = "",
) -> Command:
    """Execute a custom skill for data analysis and report generation.
    
    Use this tool to run specialized analysis skills. Available skills include
    route analysis, stage drilldown analysis, and institution analysis for
    logistics data.
    
    Args:
        skill_id: The skill identifier (string). Use one of the available skill IDs.
        params: Optional JSON string containing skill-specific parameters.
    
    Returns:
        Command with execution results including generated files and analysis output.
    """
    result = await _skill_execute_impl(runtime, skill_id, params)
    
    response_content = []
    
    if result.get("success"):
        response_content.append(f"✅ Skill '{skill_id}' executed successfully!")
        
        if result.get("stdout"):
            response_content.append(f"\n📄 Output:\n{result['stdout']}")
        
        if result.get("stderr"):
            response_content.append(f"\n⚠️ Warnings/Errors:\n{result['stderr']}")
        
        if result.get("output_files"):
            files_list = "\n".join([f"  - {Path(f).name}" for f in result["output_files"]])
            response_content.append(f"\n📁 Generated files:\n{files_list}")
    else:
        error_msg = result.get("error", "Unknown error occurred")
        response_content.append(f"❌ Skill '{skill_id}' execution failed: {error_msg}")
        
        if result.get("stderr"):
            response_content.append(f"\nDetails:\n{result['stderr']}")
    
    return Command(
        update={
            "messages": [
                ToolMessage(
                    content="\n".join(response_content),
                    tool_call_id=tool_call_id,
                ),
            ],
        },
    )


from deerflow.mcp.tools import _make_sync_tool_wrapper
skill_execute_tool.func = _make_sync_tool_wrapper(_skill_execute_impl, "skill_execute")
