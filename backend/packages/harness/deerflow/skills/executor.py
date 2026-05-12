"""
Skills execution module.
Handles executing custom skills with Node.js or Python scripts.
"""

import os
import sys
import json
import asyncio
import subprocess
import tempfile
import logging
from pathlib import Path
from typing import Dict, Any, Optional, List

from deerflow.skills.types import Skill


logger = logging.getLogger(__name__)


class SkillExecutor:
    """Executes skills with Node.js or Python scripts."""
    
    def __init__(self, skill_base_path: Optional[Path] = None):
        self.skill_base_path = skill_base_path or Path("/Users/qiweideng/deer-flow/skills")
    
    async def execute_skill(
        self,
        skill: Skill,
        params: Dict[str, Any],
        working_dir: Optional[Path] = None,
    ) -> Dict[str, Any]:
        """
        Execute a skill with given parameters.
        
        Args:
            skill: The skill to execute
            params: Parameters to pass to the skill
            working_dir: Optional working directory for execution
            
        Returns:
            Execution result
        """
        # Use the skill's directory directly
        skill_path = skill.skill_dir
        
        if not skill_path.exists():
            raise ValueError(f"Skill path not found: {skill_path}")
        
        # Determine execution method based on skill files
        execution_result = await self._execute_by_script(
            skill_path=skill_path,
            skill=skill,
            params=params,
            working_dir=working_dir,
        )
        
        return execution_result
    
    async def _execute_by_script(
        self,
        skill_path: Path,
        skill: Skill,
        params: Dict[str, Any],
        working_dir: Optional[Path] = None,
    ) -> Dict[str, Any]:
        """
        Execute skill by running its script file.
        
        Args:
            skill_path: Path to skill directory
            skill: Skill object
            params: Parameters
            working_dir: Working directory
            
        Returns:
            Execution result
        """
        # Check for analyze.js (Node.js) or analyze.py (Python)
        node_script = skill_path / "analyze.js"
        python_script = skill_path / "analyze.py"
        
        # Also check scripts subdirectory
        if not python_script.exists() and (skill_path / "scripts").exists():
            for file in (skill_path / "scripts").glob("*.py"):
                python_script = file
                break
        
        working_dir = working_dir or skill_path
        os.makedirs(working_dir, exist_ok=True)
        
        if node_script.exists():
            return await self._execute_node_script(
                script_path=node_script,
                skill_path=skill_path,
                params=params,
                working_dir=working_dir,
            )
        elif python_script.exists():
            return await self._execute_python_script(
                script_path=python_script,
                skill_path=skill_path,
                params=params,
                working_dir=working_dir,
            )
        else:
            # Fallback - return info about skill
            return {
                "success": True,
                "status": "info",
                "skill_id": skill.name,
                "message": "No executable script found for skill",
                "skill_path": str(skill_path),
                "available_files": [str(p) for p in skill_path.glob("*")],
            }
    
    async def _execute_node_script(
        self,
        script_path: Path,
        skill_path: Path,
        params: Dict[str, Any],
        working_dir: Path,
    ) -> Dict[str, Any]:
        """
        Execute a Node.js script.
        
        Args:
            script_path: Path to script
            skill_path: Skill directory
            params: Parameters
            working_dir: Working directory
            
        Returns:
            Execution result
        """
        # Write params to temp file
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            json.dump(params, f, ensure_ascii=False, indent=2)
            params_file = Path(f.name)
        
        try:
            # Prepare environment
            env = dict(os.environ)
            env["SKILL_PATH"] = str(skill_path)
            env["PARAMS_FILE"] = str(params_file)
            
            # Check for node_modules in skill directory or parent
            node_modules_path = skill_path / "node_modules"
            if not node_modules_path.exists():
                # Use parent directory's node_modules
                parent_path = skill_path.parent
                if (parent_path / "node_modules").exists():
                    node_modules_path = parent_path / "node_modules"
            
            if node_modules_path.exists():
                env["NODE_PATH"] = str(node_modules_path.parent)
            
            # Build command
            cmd = ["node", str(script_path)]
            
            # For our custom scripts, we might need to pass parameters differently
            # Check if script expects route name or other parameters
            route_name = params.get("route_name", "")
            top_n = params.get("top_n", 5)
            institution_name = params.get("institution_name", "")
            
            if route_name:
                cmd.append(route_name)
                if top_n:
                    cmd.append(str(top_n))
            
            if institution_name and len(cmd) > 2:
                cmd.append(institution_name)
            
            logger.info(f"Executing Node.js skill: {' '.join(cmd)}")
            
            # Run the script
            process = await asyncio.create_subprocess_exec(
                *cmd,
                cwd=working_dir,
                env=env,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
            )
            
            stdout, stderr = await process.communicate()
            stdout_str = stdout.decode("utf-8", errors="replace")
            stderr_str = stderr.decode("utf-8", errors="replace")
            
            # Find generated output files
            output_files = []
            if (skill_path / "输出结果").exists():
                output_files.extend([str(p) for p in (skill_path / "输出结果").glob("*")])
            if (skill_path / "outputs").exists():
                output_files.extend([str(p) for p in (skill_path / "outputs").glob("*")])
            if (skill_path / "scripts").exists():
                output_files.extend([str(p) for p in (skill_path / "scripts").glob("*.pdf")])
                output_files.extend([str(p) for p in (skill_path / "scripts").glob("*.docx")])
                output_files.extend([str(p) for p in (skill_path / "scripts").glob("*.pptx")])
            
            return {
                "success": process.returncode == 0,
                "returncode": process.returncode,
                "stdout": stdout_str,
                "stderr": stderr_str,
                "skill_id": skill_path.name,
                "output_files": output_files,
                "command": " ".join(cmd),
            }
            
        finally:
            params_file.unlink(missing_ok=True)
    
    async def _execute_python_script(
        self,
        script_path: Path,
        skill_path: Path,
        params: Dict[str, Any],
        working_dir: Path,
    ) -> Dict[str, Any]:
        """
        Execute a Python script.
        
        Args:
            script_path: Path to script
            skill_path: Skill directory
            params: Parameters
            working_dir: Working directory
            
        Returns:
            Execution result
        """
        # Write params to temp file
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False) as f:
            json.dump(params, f, ensure_ascii=False, indent=2)
            params_file = Path(f.name)
        
        try:
            # Prepare environment
            env = dict(os.environ)
            env["SKILL_PATH"] = str(skill_path)
            env["PARAMS_FILE"] = str(params_file)
            env["PYTHONPATH"] = str(skill_path) + os.pathsep + os.environ.get("PYTHONPATH", "")
            
            # Build command
            cmd = [sys.executable, str(script_path)]
            
            # Pass parameters if needed
            route_name = params.get("route_name", "")
            if route_name:
                cmd.append(route_name)
            
            logger.info(f"Executing Python skill: {' '.join(cmd)}")
            
            # Run the script
            process = await asyncio.create_subprocess_exec(
                *cmd,
                cwd=working_dir,
                env=env,
                stdout=asyncio.subprocess.PIPE,
                stderr=asyncio.subprocess.PIPE,
            )
            
            stdout, stderr = await process.communicate()
            stdout_str = stdout.decode("utf-8", errors="replace")
            stderr_str = stderr.decode("utf-8", errors="replace")
            
            # Find generated output files
            output_files = []
            if (skill_path / "scripts").exists():
                output_files.extend([str(p) for p in (skill_path / "scripts").glob("*.pdf")])
                output_files.extend([str(p) for p in (skill_path / "scripts").glob("*.docx")])
                output_files.extend([str(p) for p in (skill_path / "scripts").glob("*.png")])
            
            return {
                "success": process.returncode == 0,
                "returncode": process.returncode,
                "stdout": stdout_str,
                "stderr": stderr_str,
                "skill_id": skill_path.name,
                "output_files": output_files,
                "command": " ".join(cmd),
            }
            
        finally:
            params_file.unlink(missing_ok=True)


# Global executor instance
_executor: Optional[SkillExecutor] = None


def get_skill_executor() -> SkillExecutor:
    """Get the global skill executor."""
    global _executor
    if _executor is None:
        _executor = SkillExecutor()
    return _executor
