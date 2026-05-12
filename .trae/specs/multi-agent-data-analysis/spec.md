# 多 Agent 数据分析框架 Spec

## Why

当前 DeerFlow 缺乏专门针对数据分析场景的多 Agent 协作框架。用户需要：
1. 智能问数能力（自然语言转 SQL 并执行查询）
2. 数据分析能力（基于 PandasAI 进行自动化数据分析）
3. 自定义分析报告生成能力（用户上传 MD 模板，自动生成报告）

构建一个多 Agent 框架可以更好地组织这些能力，实现专业化的任务处理和协作。

## What Changes

### 新增组件

- **SQLBot Agent**：接入 DataEase SQLBot MCP Server，实现智能问数能力
- **PandasAI Agent**：基于 PandasAI 库实现数据分析能力（需自建 MCP Server 或直接集成）
- **Report Generator Skill**：自定义分析报告生成 Skill，支持用户上传 MD 模板
- **Skill Template Converter**：将用户上传的 MD 文档转换为 DeerFlow Skill 格式
- **Lead Agent 协调层**：协调多个专业 Agent 完成复杂数据分析任务

### 架构设计

```
┌─────────────────────────────────────────────────────────────────┐
│                    Lead Agent (协调层)                           │
│  ┌─────────────────────────────────────────────────────────┐   │
│  │  任务路由 → 判断任务类型 → 分发到专业 Agent               │   │
│  └─────────────────────────────────────────────────────────┘   │
└─────────────────────────────────────────────────────────────────┘
                              │
          ┌───────────────────┼───────────────────┐
          ▼                   ▼                   ▼
┌─────────────────┐ ┌─────────────────┐ ┌─────────────────┐
│  SQLBot Agent   │ │ PandasAI Agent  │ │ Report Agent    │
│  (智能问数)      │ │  (数据分析)      │ │  (报告生成)      │
├─────────────────┤ ├─────────────────┤ ├─────────────────┤
│ MCP: sqlbot     │ │ MCP: pandasai   │ │ Skill: report   │
│ - mcp_start     │ │ - analyze_data  │ │ - template_load │
│ - mcp_question  │ │ - visualize     │ │ - data_merge    │
│                 │ │ - insight_gen   │ │ - format_output │
└─────────────────┘ └─────────────────┘ └─────────────────┘
```

## Impact

- Affected specs: Agent Core, Sub-Agent System, MCP Server Integration, Skills System
- Affected code:
  - `backend/packages/harness/deerflow/agents/` - Agent 定义
  - `backend/packages/harness/deerflow/subagents/` - Sub-Agent 配置
  - `backend/mcp_servers/` - 自定义 MCP Server 实现
  - `skills/custom/` - 自定义 Skills
  - `extensions_config.json` - MCP Server 配置

## ADDED Requirements

### Requirement: SQLBot MCP Server 集成

系统应集成 DataEase SQLBot MCP Server，实现智能问数能力。

#### Scenario: MCP Server 配置
- **WHEN** 系统启动时
- **THEN** 加载 SQLBot MCP Server 配置
- **AND** 使用 SSE 协议连接到 SQLBot 服务
- **AND** 注册 mcp_start 和 mcp_question 工具

#### Scenario: 用户登录认证
- **WHEN** 用户首次使用 SQLBot Agent
- **THEN** 调用 mcp_start 工具进行认证
- **AND** 获取 access_token 和 chat_id
- **AND** 缓存认证信息供后续使用

#### Scenario: 自然语言查询数据库
- **WHEN** 用户输入"查询上个月销售额前10的产品"
- **THEN** 调用 mcp_question 工具
- **AND** 返回生成的 SQL 语句
- **AND** 返回查询结果数据表
- **AND** 返回可视化图表（如有）

#### Scenario: 上下文保持
- **WHEN** 用户在同一会话中继续提问
- **THEN** 使用相同的 chat_id 维持上下文
- **AND** 不重复调用 mcp_start
- **AND** 保持对话连贯性

### Requirement: SQLBot MCP Server 配置格式

SQLBot MCP Server 使用 SSE 协议，配置格式如下：

```json
{
  "mcp_servers": [
    {
      "name": "sqlbot",
      "type": "sse",
      "url": "http://${SQLBOT_HOST}:8001/mcp",
      "enabled": true
    }
  ]
}
```

**工具说明：**

| 工具名 | 参数 | 返回值 | 说明 |
|--------|------|--------|------|
| mcp_start | username, password | access_token, chat_id | 登录认证 |
| mcp_question | token, chat_id, question | SQL, 数据表, 图表 | 提交问题 |

### Requirement: PandasAI 数据分析 Agent

系统应提供 PandasAI Agent，实现自动化数据分析能力。

#### Scenario: 自动数据分析
- **WHEN** 用户上传数据文件并请求分析
- **THEN** PandasAI Agent 自动识别数据类型
- **AND** 生成统计摘要
- **AND** 识别数据模式和异常值
- **AND** 生成可视化图表

#### Scenario: 自然语言数据查询
- **WHEN** 用户用自然语言提问关于数据的问题
- **THEN** PandasAI Agent 理解问题并生成相应分析
- **AND** 返回结构化的分析结果

#### Scenario: 多数据源关联分析
- **WHEN** 用户提供多个数据文件
- **THEN** PandasAI Agent 支持多 DataFrame 关联
- **AND** 自动识别关联字段
- **AND** 生成关联分析结果

### Requirement: PandasAI MCP Server 实现

由于 PandasAI 没有现成的 MCP Server，需要自建实现。

**支持国内大模型：** PandasAI 通过 LiteLLM 支持 OpenAI 兼容 API，可以接入国内大模型（如 DeepSeek、Qwen、MiniMax 等）。

```python
# backend/mcp_servers/pandasai/server.py

from mcp.server import Server
from mcp.types import Tool, TextContent
import pandasai as pai
from pandasai_litellm.litellm import LiteLLM
import os

server = Server("pandasai")

def get_llm():
    """获取配置的 LLM，支持国内大模型"""
    llm_provider = os.getenv("PANDASAI_LLM_PROVIDER", "deepseek")
    
    if llm_provider == "deepseek":
        return LiteLLM(
            model="deepseek/deepseek-chat",
            api_key=os.getenv("DEEPSEEK_API_KEY"),
            base_url="https://api.deepseek.com/v1"
        )
    elif llm_provider == "qwen":
        return LiteLLM(
            model="openai/qwen-turbo",
            api_key=os.getenv("DASHSCOPE_API_KEY"),
            base_url="https://dashscope.aliyuncs.com/compatible-mode/v1"
        )
    elif llm_provider == "minimax":
        return LiteLLM(
            model="openai/MiniMax-M2.7",
            api_key=os.getenv("MINIMAX_API_KEY"),
            base_url="https://api.minimaxi.com/v1"
        )
    else:
        return LiteLLM(
            model=os.getenv("OPENAI_MODEL", "gpt-4"),
            api_key=os.getenv("OPENAI_API_KEY")
        )

@server.list_tools()
async def list_tools() -> list[Tool]:
    return [
        Tool(
            name="analyze_data",
            description="分析数据文件，生成统计摘要和洞察",
            inputSchema={
                "type": "object",
                "properties": {
                    "file_path": {"type": "string", "description": "数据文件路径"},
                    "question": {"type": "string", "description": "分析问题"}
                },
                "required": ["file_path"]
            }
        ),
        Tool(
            name="visualize_data",
            description="生成数据可视化图表",
            inputSchema={
                "type": "object",
                "properties": {
                    "file_path": {"type": "string"},
                    "chart_type": {"type": "string", "enum": ["bar", "line", "pie", "scatter", "histogram"]},
                    "x_column": {"type": "string"},
                    "y_column": {"type": "string"}
                },
                "required": ["file_path"]
            }
        )
    ]
```

**支持的国内大模型配置：**

| 模型 | Provider 环境变量 | API Key 环境变量 | Base URL |
|------|-------------------|------------------|----------|
| DeepSeek | `PANDASAI_LLM_PROVIDER=deepseek` | `DEEPSEEK_API_KEY` | https://api.deepseek.com/v1 |
| 通义千问 | `PANDASAI_LLM_PROVIDER=qwen` | `DASHSCOPE_API_KEY` | https://dashscope.aliyuncs.com/compatible-mode/v1 |
| MiniMax | `PANDASAI_LLM_PROVIDER=minimax` | `MINIMAX_API_KEY` | https://api.minimaxi.com/v1 |

### Requirement: 自定义 Skill 模板转换

系统应支持将用户上传的 MD 文档转换为 DeerFlow Skill 格式。

#### Scenario: MD 文档转 Skill
- **WHEN** 用户上传一个 MD 格式的分析模板文档
- **THEN** 系统解析 MD 文档结构
- **AND** 提取模板中的占位符和变量
- **AND** 生成符合 DeerFlow 规范的 SKILL.md 文件
- **AND** 创建必要的支持文件结构

#### Scenario: 模板变量提取
- **WHEN** 系统解析模板文档
- **THEN** 识别 `{{variable}}` 格式的变量
- **AND** 识别 `{% section %}` 格式的区块
- **AND** 生成变量定义和类型推断

#### Scenario: 支持的模板目录结构
- **WHEN** 生成 Skill 目录
- **THEN** 创建以下目录结构：
  - `references/` - 参考资料
  - `templates/` - 模板文件
  - `scripts/` - 执行脚本
  - `assets/` - 静态资源

### Requirement: 分析报告生成

系统应支持基于自定义模板生成分析报告。

#### Scenario: 基于模板生成报告
- **WHEN** 用户选择一个报告模板并提供数据
- **THEN** 系统加载对应的 Skill
- **AND** 调用相关 Agent 进行数据分析
- **AND** 将分析结果填充到模板中
- **AND** 生成最终的报告文件

#### Scenario: 多数据源合并
- **WHEN** 报告需要多个数据源的数据
- **THEN** 系统协调多个 Agent 获取数据
- **AND** 合并数据到统一格式
- **AND** 按模板要求组织内容

#### Scenario: 报告格式输出
- **WHEN** 报告生成完成
- **THEN** 支持 Markdown 格式输出
- **AND** 支持 HTML 格式输出
- **AND** 支持 PDF 格式输出（可选）

### Requirement: 多 Agent 协调

系统应提供 Lead Agent 协调层，实现多 Agent 任务分发和结果聚合。

#### Scenario: 复杂任务分解
- **WHEN** 用户请求一个复杂的数据分析任务
- **THEN** Lead Agent 分析任务需求
- **AND** 将任务分解为子任务
- **AND** 分发到合适的专业 Agent
- **AND** 聚合各 Agent 的结果

#### Scenario: Agent 间协作
- **WHEN** 一个任务需要多个 Agent 协作
- **THEN** 系统按依赖顺序执行
- **AND** 传递中间结果
- **AND** 处理 Agent 间的数据格式转换

#### Scenario: 任务类型识别
- **WHEN** Lead Agent 接收用户请求
- **THEN** 识别任务类型：
  - 问数任务 → SQLBot Agent
  - 分析任务 → PandasAI Agent
  - 报告任务 → Report Agent
  - 混合任务 → 多 Agent 协作

## MODIFIED Requirements

### Requirement: Sub-Agent 配置扩展

扩展 `config.yaml` 中的 subagents 配置，支持自定义专业 Agent。

```yaml
subagents:
  custom_agents:
    sqlbot:
      description: "智能问数专家，将自然语言转换为 SQL 并执行查询"
      system_prompt: |
        你是一名数据库查询专家，擅长将自然语言转换为 SQL 查询。
        使用 SQLBot 工具完成用户的问数请求。
        
        工作流程：
        1. 首次使用时调用 mcp_start 获取认证信息
        2. 使用 mcp_question 提交用户问题
        3. 返回 SQL、数据和图表结果
      tools:
        - mcp_sqlbot_start
        - mcp_sqlbot_question
      mcp_servers:
        - sqlbot
      model: inherit
      max_turns: 50
      timeout_seconds: 300

    pandasai:
      description: "数据分析专家，基于 PandasAI 进行自动化数据分析"
      system_prompt: |
        你是一名数据分析专家，擅长使用 PandasAI 进行数据分析。
        
        工作流程：
        1. 加载用户提供的数据文件
        2. 理解用户的数据分析需求
        3. 生成统计摘要和可视化图表
        4. 提供数据洞察和建议
      tools:
        - mcp_pandasai_analyze_data
        - mcp_pandasai_visualize_data
      mcp_servers:
        - pandasai
      model: inherit
      max_turns: 80
      timeout_seconds: 600
```

### Requirement: MCP Server 配置

新增 SQLBot 和 PandasAI MCP Server 配置支持。

```json
{
  "mcp_servers": [
    {
      "name": "sqlbot",
      "type": "sse",
      "url": "http://${SQLBOT_HOST}:8001/mcp",
      "enabled": true
    },
    {
      "name": "pandasai",
      "type": "stdio",
      "command": ["python", "-m", "pandasai_mcp_server"],
      "env": {
        "OPENAI_API_KEY": "$OPENAI_API_KEY"
      },
      "enabled": true
    }
  ]
}
```

### Requirement: 环境变量配置

在 `.env` 中添加必要的配置：

```bash
# SQLBot MCP Server
SQLBOT_HOST=localhost
SQLBOT_USERNAME=admin
SQLBOT_PASSWORD=SQLBot@123456

# PandasAI LLM 配置（选择一个）
# 方式一：使用 DeepSeek
PANDASAI_LLM_PROVIDER=deepseek
DEEPSEEK_API_KEY=your-deepseek-api-key

# 方式二：使用通义千问
# PANDASAI_LLM_PROVIDER=qwen
# DASHSCOPE_API_KEY=your-dashscope-api-key

# 方式三：使用 MiniMax
# PANDASAI_LLM_PROVIDER=minimax
# MINIMAX_API_KEY=your-minimax-api-key

# 方式四：使用 OpenAI
# PANDASAI_LLM_PROVIDER=openai
# OPENAI_API_KEY=your-openai-api-key
# OPENAI_MODEL=gpt-4
```

## REMOVED Requirements

无移除的需求。
