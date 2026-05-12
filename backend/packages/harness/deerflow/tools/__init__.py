from .tools import get_available_tools

__all__ = ["get_available_tools", "skill_manage_tool", "skill_execute_tool"]


def __getattr__(name: str):
    if name == "skill_manage_tool":
        from .skill_manage_tool import skill_manage_tool

        return skill_manage_tool
    if name == "skill_execute_tool":
        from .skill_execute_tool import skill_execute_tool

        return skill_execute_tool
    raise AttributeError(name)
