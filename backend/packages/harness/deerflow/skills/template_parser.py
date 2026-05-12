"""Template parser for converting user-uploaded MD documents to DeerFlow Skill format.

This module provides functionality to:
1. Parse MD documents and extract structure
2. Identify template variables ({{variable}})
3. Identify template blocks ({% block %})
4. Infer variable types from context
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Any


class VariableType(Enum):
    STRING = "string"
    NUMBER = "number"
    DATE = "date"
    LIST = "list"
    BOOLEAN = "boolean"
    TABLE = "table"
    CHART = "chart"
    IMAGE = "image"
    UNKNOWN = "unknown"


@dataclass
class TemplateVariable:
    name: str
    var_type: VariableType
    description: str = ""
    default_value: Any = None
    required: bool = True
    source_line: int = 0


@dataclass
class TemplateBlock:
    name: str
    content: str
    variables: list[TemplateVariable] = field(default_factory=list)
    source_line: int = 0


@dataclass
class TemplateSection:
    title: str
    level: int
    content: str
    source_line: int = 0


@dataclass
class ParsedTemplate:
    title: str
    description: str
    variables: list[TemplateVariable] = field(default_factory=list)
    blocks: list[TemplateBlock] = field(default_factory=list)
    sections: list[TemplateSection] = field(default_factory=list)
    raw_content: str = ""
    frontmatter: dict[str, Any] = field(default_factory=dict)


VARIABLE_PATTERN = re.compile(r"\{\{\s*([a-zA-Z_][a-zA-Z0-9_]*)\s*\}\}")
BLOCK_START_PATTERN = re.compile(r"\{%\s*(\w+)\s*%\}")
BLOCK_END_PATTERN = re.compile(r"\{%\s*end(\w*)\s*%\}")
SECTION_PATTERN = re.compile(r"^(#{1,6})\s+(.+)$", re.MULTILINE)
FRONTMATTER_PATTERN = re.compile(r"^---\s*\n(.*?)\n---\s*\n", re.DOTALL)

TYPE_HINTS: dict[str, VariableType] = {
    "date": VariableType.DATE,
    "time": VariableType.DATE,
    "datetime": VariableType.DATE,
    "timestamp": VariableType.DATE,
    "number": VariableType.NUMBER,
    "count": VariableType.NUMBER,
    "amount": VariableType.NUMBER,
    "total": VariableType.NUMBER,
    "sum": VariableType.NUMBER,
    "avg": VariableType.NUMBER,
    "average": VariableType.NUMBER,
    "percentage": VariableType.NUMBER,
    "ratio": VariableType.NUMBER,
    "rate": VariableType.NUMBER,
    "list": VariableType.LIST,
    "items": VariableType.LIST,
    "rows": VariableType.LIST,
    "records": VariableType.LIST,
    "table": VariableType.TABLE,
    "data": VariableType.TABLE,
    "dataset": VariableType.TABLE,
    "chart": VariableType.CHART,
    "graph": VariableType.CHART,
    "figure": VariableType.CHART,
    "plot": VariableType.CHART,
    "image": VariableType.IMAGE,
    "picture": VariableType.IMAGE,
    "photo": VariableType.IMAGE,
    "screenshot": VariableType.IMAGE,
    "enabled": VariableType.BOOLEAN,
    "disabled": VariableType.BOOLEAN,
    "active": VariableType.BOOLEAN,
    "visible": VariableType.BOOLEAN,
    "show": VariableType.BOOLEAN,
    "hide": VariableType.BOOLEAN,
}


def infer_variable_type(var_name: str, context: str = "") -> VariableType:
    var_lower = var_name.lower()
    for hint, var_type in TYPE_HINTS.items():
        if hint in var_lower:
            return var_type
    context_lower = context.lower()
    if "table" in context_lower or "|" in context:
        return VariableType.TABLE
    if "chart" in context_lower or "graph" in context_lower:
        return VariableType.CHART
    if "image" in context_lower or "![[" in context:
        return VariableType.IMAGE
    return VariableType.STRING


def extract_variables(content: str) -> list[TemplateVariable]:
    variables: list[TemplateVariable] = []
    seen: set[str] = set()
    lines = content.split("\n")
    for line_num, line in enumerate(lines, 1):
        for match in VARIABLE_PATTERN.finditer(line):
            var_name = match.group(1)
            if var_name in seen:
                continue
            seen.add(var_name)
            context_start = max(0, match.start() - 50)
            context_end = min(len(line), match.end() + 50)
            context = line[context_start:context_end]
            var_type = infer_variable_type(var_name, context)
            variables.append(
                TemplateVariable(
                    name=var_name,
                    var_type=var_type,
                    description=f"Variable '{var_name}' extracted from template",
                    required=True,
                    source_line=line_num,
                )
            )
    return variables


def extract_blocks(content: str) -> list[TemplateBlock]:
    blocks: list[TemplateBlock] = []
    lines = content.split("\n")
    block_stack: list[tuple[str, int, int]] = []
    for line_num, line in enumerate(lines, 1):
        for match in BLOCK_START_PATTERN.finditer(line):
            block_name = match.group(1)
            block_stack.append((block_name, line_num, match.start()))
        for match in BLOCK_END_PATTERN.finditer(line):
            if block_stack:
                block_name, start_line, start_pos = block_stack.pop()
                block_content = "\n".join(lines[start_line - 1 : line_num])
                variables = extract_variables(block_content)
                blocks.append(
                    TemplateBlock(
                        name=block_name,
                        content=block_content,
                        variables=variables,
                        source_line=start_line,
                    )
                )
    return blocks


def extract_sections(content: str) -> list[TemplateSection]:
    sections: list[TemplateSection] = []
    lines = content.split("\n")
    for line_num, line in enumerate(lines, 1):
        match = SECTION_PATTERN.match(line)
        if match:
            level = len(match.group(1))
            title = match.group(2).strip()
            sections.append(
                TemplateSection(
                    title=title,
                    level=level,
                    content=line,
                    source_line=line_num,
                )
            )
    return sections


def extract_frontmatter(content: str) -> tuple[dict[str, Any], str]:
    match = FRONTMATTER_PATTERN.match(content)
    if match:
        import yaml

        try:
            frontmatter = yaml.safe_load(match.group(1)) or {}
        except yaml.YAMLError:
            frontmatter = {}
        remaining_content = content[match.end() :]
        return frontmatter, remaining_content
    return {}, content


def extract_title_and_description(content: str, sections: list[TemplateSection]) -> tuple[str, str]:
    title = ""
    description = ""
    if sections:
        first_section = sections[0]
        if first_section.level == 1:
            title = first_section.title
    lines = content.split("\n")
    desc_lines: list[str] = []
    in_desc = False
    for line in lines:
        if line.startswith("# "):
            if not title:
                title = line[2:].strip()
            in_desc = True
            continue
        if in_desc:
            if line.startswith("#") or line.strip() == "":
                if desc_lines:
                    break
                continue
            desc_lines.append(line.strip())
    description = " ".join(desc_lines)[:500]
    if not title:
        title = "untitled-skill"
    if not description:
        description = "A custom skill created from user-uploaded template."
    return title, description


def parse_template(content: str) -> ParsedTemplate:
    frontmatter, remaining_content = extract_frontmatter(content)
    variables = extract_variables(remaining_content)
    blocks = extract_blocks(remaining_content)
    sections = extract_sections(remaining_content)
    title, description = extract_title_and_description(remaining_content, sections)
    if "name" in frontmatter:
        title = frontmatter["name"]
    if "description" in frontmatter:
        description = frontmatter["description"]
    return ParsedTemplate(
        title=title,
        description=description,
        variables=variables,
        blocks=blocks,
        sections=sections,
        raw_content=content,
        frontmatter=frontmatter,
    )


def parse_template_file(file_path: Path) -> ParsedTemplate:
    content = file_path.read_text(encoding="utf-8")
    return parse_template(content)


def generate_variable_schema(variables: list[TemplateVariable]) -> dict[str, Any]:
    schema: dict[str, Any] = {"type": "object", "properties": {}, "required": []}
    for var in variables:
        prop: dict[str, Any] = {"description": var.description or f"The {var.name} value"}
        if var.var_type == VariableType.STRING:
            prop["type"] = "string"
        elif var.var_type == VariableType.NUMBER:
            prop["type"] = "number"
        elif var.var_type == VariableType.BOOLEAN:
            prop["type"] = "boolean"
        elif var.var_type == VariableType.DATE:
            prop["type"] = "string"
            prop["format"] = "date-time"
        elif var.var_type == VariableType.LIST:
            prop["type"] = "array"
            prop["items"] = {"type": "string"}
        elif var.var_type == VariableType.TABLE:
            prop["type"] = "array"
            prop["items"] = {"type": "object"}
        elif var.var_type == VariableType.CHART:
            prop["type"] = "object"
            prop["description"] = "Chart configuration object"
        elif var.var_type == VariableType.IMAGE:
            prop["type"] = "string"
            prop["format"] = "uri"
        else:
            prop["type"] = "string"
        if var.default_value is not None:
            prop["default"] = var.default_value
        schema["properties"][var.name] = prop
        if var.required:
            schema["required"].append(var.name)
    return schema
