"""Skill generator for converting parsed templates to DeerFlow Skill format.

This module provides functionality to:
1. Generate SKILL.md file from parsed template
2. Generate skill.yaml metadata
3. Create supporting directory structure
4. Generate example scripts and templates
"""

from __future__ import annotations

import re
from datetime import UTC, datetime
from pathlib import Path
from typing import Any

import yaml

from deerflow.skills.manager import (
    ALLOWED_SUPPORT_SUBDIRS,
    atomic_write,
    get_custom_skill_dir,
    validate_skill_name,
)
from deerflow.skills.template_parser import (
    ParsedTemplate,
    TemplateVariable,
    VariableType,
    generate_variable_schema,
)


def generate_skill_name(title: str) -> str:
    name = title.lower()
    name = re.sub(r"[^a-z0-9\s-]", "", name)
    name = re.sub(r"\s+", "-", name)
    name = re.sub(r"-+", "-", name)
    name = name.strip("-")
    if not name:
        name = "custom-skill"
    return validate_skill_name(name)


def generate_skill_description(template: ParsedTemplate) -> str:
    desc = template.description
    if template.variables:
        var_list = ", ".join(v.name for v in template.variables[:5])
        if len(template.variables) > 5:
            var_list += f", and {len(template.variables) - 5} more"
        desc += f" This skill processes the following variables: {var_list}."
    return desc[:1024]


def generate_frontmatter(template: ParsedTemplate, skill_name: str) -> str:
    description = generate_skill_description(template)
    frontmatter: dict[str, Any] = {
        "name": skill_name,
        "description": description,
    }
    if template.frontmatter.get("version"):
        frontmatter["version"] = template.frontmatter["version"]
    if template.frontmatter.get("author"):
        frontmatter["author"] = template.frontmatter["author"]
    if template.frontmatter.get("license"):
        frontmatter["license"] = template.frontmatter["license"]
    return yaml.dump(frontmatter, allow_unicode=True, sort_keys=False)


def generate_skill_instructions(template: ParsedTemplate) -> str:
    lines: list[str] = []
    lines.append(f"# {template.title}")
    lines.append("")
    lines.append(template.description)
    lines.append("")
    if template.variables:
        lines.append("## Variables")
        lines.append("")
        lines.append("This skill uses the following variables:")
        lines.append("")
        for var in template.variables:
            var_type = var.var_type.value
            required = "required" if var.required else "optional"
            lines.append(f"- **{var.name}** ({var_type}, {required}): {var.description or 'Variable value'}")
        lines.append("")
    if template.sections:
        lines.append("## Template Structure")
        lines.append("")
        lines.append("The report follows this structure:")
        lines.append("")
        for section in template.sections[:10]:
            indent = "  " * (section.level - 1)
            lines.append(f"{indent}- {section.title}")
        if len(template.sections) > 10:
            lines.append(f"  - ... and {len(template.sections) - 10} more sections")
        lines.append("")
    lines.append("## Usage")
    lines.append("")
    lines.append("1. Prepare the required variable values")
    lines.append("2. Call this skill with the variables")
    lines.append("3. The skill will generate the output based on the template")
    lines.append("")
    lines.append("## Output")
    lines.append("")
    lines.append("The skill generates a formatted document based on the template structure.")
    return "\n".join(lines)


def generate_skill_md(template: ParsedTemplate, skill_name: str) -> str:
    frontmatter = generate_frontmatter(template, skill_name)
    instructions = generate_skill_instructions(template)
    return f"---\n{frontmatter}---\n\n{instructions}"


def generate_skill_yaml(template: ParsedTemplate, skill_name: str) -> str:
    config: dict[str, Any] = {
        "name": skill_name,
        "version": template.frontmatter.get("version", "1.0.0"),
        "description": generate_skill_description(template),
        "created_at": datetime.now(UTC).isoformat(),
        "source": "template-converter",
    }
    if template.variables:
        config["variables"] = {
            var.name: {
                "type": var.var_type.value,
                "description": var.description or f"The {var.name} value",
                "required": var.required,
            }
            for var in template.variables
        }
        config["variable_schema"] = generate_variable_schema(template.variables)
    return yaml.dump(config, allow_unicode=True, sort_keys=False)


def generate_template_file(template: ParsedTemplate) -> str:
    return template.raw_content


def generate_example_script(template: ParsedTemplate, skill_name: str) -> str:
    lines: list[str] = [
        f'"""Example script for {skill_name} skill."""',
        "",
        "import json",
        "from pathlib import Path",
        "",
        "",
        "def load_template() -> str:",
        f'    """Load the template file for {skill_name}."""',
        f'    template_path = Path(__file__).parent.parent / "templates" / "template.md"',
        '    return template_path.read_text(encoding="utf-8")',
        "",
        "",
        "def render_template(template: str, variables: dict) -> str:",
        '    """Render template with variables."""',
        "    result = template",
        "    for key, value in variables.items():",
        '        placeholder = f"{{{{ {key} }}}}"',
        "        if isinstance(value, list):",
        '            value = "\\n".join(str(v) for v in value)',
        "        elif isinstance(value, dict):",
        '            value = json.dumps(value, ensure_ascii=False, indent=2)',
        "        result = result.replace(placeholder, str(value))",
        "    return result",
        "",
        "",
        "def main():",
        '    """Main function."""',
        "    template = load_template()",
        "",
        "    # Example variables",
        "    variables = {",
    ]
    for var in template.variables[:5]:
        if var.var_type == VariableType.STRING:
            lines.append(f'        "{var.name}": "Example {var.name}",')
        elif var.var_type == VariableType.NUMBER:
            lines.append(f'        "{var.name}": 100,')
        elif var.var_type == VariableType.BOOLEAN:
            lines.append(f'        "{var.name}": True,')
        elif var.var_type == VariableType.DATE:
            lines.append(f'        "{var.name}": "2024-01-01",')
        elif var.var_type == VariableType.LIST:
            lines.append(f'        "{var.name}": ["item1", "item2"],')
        elif var.var_type == VariableType.TABLE:
            lines.append(f'        "{var.name}": [{{"col1": "val1"}}],')
        else:
            lines.append(f'        "{var.name}": "Example value",')
    lines.extend(
        [
            "    }",
            "",
            "    result = render_template(template, variables)",
            '    print(result)',
            "",
            "",
            'if __name__ == "__main__":',
            "    main()",
        ]
    )
    return "\n".join(lines)


async def create_skill_from_template(
    template: ParsedTemplate,
    skill_name: str | None = None,
    *,
    overwrite: bool = False,
) -> dict[str, Any]:
    from deerflow.skills.manager import custom_skill_exists

    if skill_name is None:
        skill_name = generate_skill_name(template.title)
    else:
        skill_name = validate_skill_name(skill_name)
    if not overwrite and custom_skill_exists(skill_name):
        raise ValueError(f"Skill '{skill_name}' already exists. Use overwrite=True to replace it.")
    skill_dir = get_custom_skill_dir(skill_name)
    skill_dir.mkdir(parents=True, exist_ok=True)
    skill_md_content = generate_skill_md(template, skill_name)
    skill_md_path = skill_dir / "SKILL.md"
    atomic_write(skill_md_path, skill_md_content)
    skill_yaml_content = generate_skill_yaml(template, skill_name)
    skill_yaml_path = skill_dir / "skill.yaml"
    atomic_write(skill_yaml_path, skill_yaml_content)
    for subdir in ALLOWED_SUPPORT_SUBDIRS:
        (skill_dir / subdir).mkdir(exist_ok=True)
    template_path = skill_dir / "templates" / "template.md"
    template_content = generate_template_file(template)
    atomic_write(template_path, template_content)
    script_path = skill_dir / "scripts" / "render_template.py"
    script_content = generate_example_script(template, skill_name)
    atomic_write(script_path, script_content)
    return {
        "success": True,
        "skill_name": skill_name,
        "skill_dir": str(skill_dir),
        "variables": [
            {
                "name": v.name,
                "type": v.var_type.value,
                "required": v.required,
                "description": v.description,
            }
            for v in template.variables
        ],
        "sections": [{"title": s.title, "level": s.level} for s in template.sections],
        "message": f"Skill '{skill_name}' created successfully at {skill_dir}",
    }


async def create_skill_from_content(
    content: str,
    skill_name: str | None = None,
    *,
    overwrite: bool = False,
) -> dict[str, Any]:
    from deerflow.skills.template_parser import parse_template

    template = parse_template(content)
    return await create_skill_from_template(template, skill_name, overwrite=overwrite)
