"""Tests for template parser and skill generator."""

import pytest
from deerflow.skills.template_parser import (
    ParsedTemplate,
    TemplateVariable,
    VariableType,
    extract_variables,
    extract_sections,
    parse_template,
    infer_variable_type,
)
from deerflow.skills.skill_generator import (
    generate_skill_name,
    generate_skill_description,
    generate_skill_md,
)


class TestTemplateParser:
    def test_extract_variables_simple(self):
        content = "Hello {{ name }}, your order {{ order_id }} is ready."
        variables = extract_variables(content)
        assert len(variables) == 2
        assert variables[0].name == "name"
        assert variables[1].name == "order_id"

    def test_extract_variables_with_type_hints(self):
        content = "Total: {{ total_amount }}, Date: {{ order_date }}, Items: {{ item_list }}"
        variables = extract_variables(content)
        assert variables[0].name == "total_amount"
        assert variables[0].var_type == VariableType.NUMBER
        assert variables[1].name == "order_date"
        assert variables[1].var_type == VariableType.DATE
        assert variables[2].name == "item_list"
        assert variables[2].var_type == VariableType.LIST

    def test_extract_sections(self):
        content = """# Main Title

## Section 1

### Subsection 1.1

## Section 2
"""
        sections = extract_sections(content)
        assert len(sections) == 4
        assert sections[0].title == "Main Title"
        assert sections[0].level == 1
        assert sections[1].title == "Section 1"
        assert sections[1].level == 2

    def test_parse_template_full(self):
        content = """---
name: test-skill
description: A test skill
---

# Test Report

This is a test report template.

## Summary

Total sales: {{ total_sales }}
Date: {{ report_date }}

## Details

| Product | Amount |
|---------|--------|
{{ product_table }}
"""
        template = parse_template(content)
        assert template.title == "test-skill"
        assert "test skill" in template.description.lower()
        assert len(template.variables) == 3
        assert template.frontmatter.get("name") == "test-skill"

    def test_infer_variable_type(self):
        assert infer_variable_type("total_amount") == VariableType.NUMBER
        assert infer_variable_type("order_date") == VariableType.DATE
        assert infer_variable_type("item_list") == VariableType.LIST
        assert infer_variable_type("product_table") == VariableType.TABLE
        assert infer_variable_type("sales_chart") == VariableType.CHART
        assert infer_variable_type("screenshot_image") == VariableType.IMAGE
        assert infer_variable_type("random_name") == VariableType.STRING


class TestSkillGenerator:
    def test_generate_skill_name(self):
        assert generate_skill_name("Sales Report") == "sales-report"
        assert generate_skill_name("Q4 2024 Analysis!") == "q4-2024-analysis"
        assert generate_skill_name("Test   Skill   Name") == "test-skill-name"

    def test_generate_skill_description(self):
        template = ParsedTemplate(
            title="Test",
            description="A test template",
            variables=[
                TemplateVariable(name="var1", var_type=VariableType.STRING, description="First var"),
                TemplateVariable(name="var2", var_type=VariableType.NUMBER, description="Second var"),
            ],
        )
        desc = generate_skill_description(template)
        assert "test template" in desc.lower()
        assert "var1" in desc
        assert "var2" in desc

    def test_generate_skill_md(self):
        template = ParsedTemplate(
            title="Test Skill",
            description="A test skill for testing",
            variables=[
                TemplateVariable(name="name", var_type=VariableType.STRING, description="User name"),
            ],
            sections=[],
        )
        skill_md = generate_skill_md(template, "test-skill")
        assert "---" in skill_md
        assert "name: test-skill" in skill_md
        assert "# Test Skill" in skill_md
        assert "## Variables" in skill_md
