# Tasks

## Phase 1: MCP Server 集成

- [ ] Task 1: 配置 SQLBot MCP Server
  - [ ] SubTask 1.1: 在 `extensions_config.json` 中添加 sqlbot MCP Server 配置（SSE 协议）
  - [ ] SubTask 1.2: 在 `.env` 中添加 SQLBOT_HOST、SQLBOT_USERNAME、SQLBOT_PASSWORD 配置
  - [ ] SubTask 1.3: 验证 SQLBot MCP Server 连接（mcp_start 和 mcp_question 工具）
  - [ ] SubTask 1.4: 实现 SQLBot 认证信息缓存机制

- [ ] Task 2: 创建 PandasAI MCP Server
  - [ ] SubTask 2.1: 创建 `backend/mcp_servers/pandasai/` 目录结构
  - [ ] SubTask 2.2: 实现 MCP Server 骨架（基于 mcp Python SDK）
  - [ ] SubTask 2.3: 实现多 LLM 支持（DeepSeek、Qwen、MiniMax、OpenAI）
  - [ ] SubTask 2.4: 实现 analyze_data 工具（数据分析）
  - [ ] SubTask 2.5: 实现 visualize_data 工具（数据可视化）
  - [ ] SubTask 2.6: 在 `extensions_config.json` 中添加 pandasai MCP Server 配置
  - [ ] SubTask 2.7: 编写 PandasAI MCP Server 启动脚本

## Phase 2: 自定义 Agent 实现

- [ ] Task 3: 实现 SQLBot Sub-Agent
  - [ ] SubTask 3.1: 创建 `backend/packages/harness/deerflow/subagents/builtins/sqlbot_agent.py`
  - [ ] SubTask 3.2: 定义 SQLBot Agent 的系统提示词（包含认证流程说明）
  - [ ] SubTask 3.3: 实现 access_token 和 chat_id 的会话级缓存
  - [ ] SubTask 3.4: 在 `config.yaml` 中注册 SQLBot 自定义 Agent

- [ ] Task 4: 实现 PandasAI Sub-Agent
  - [ ] SubTask 4.1: 创建 `backend/packages/harness/deerflow/subagents/builtins/pandasai_agent.py`
  - [ ] SubTask 4.2: 定义 PandasAI Agent 的系统提示词
  - [ ] SubTask 4.3: 配置工具绑定（analyze_data, visualize_data）
  - [ ] SubTask 4.4: 在 `config.yaml` 中注册 PandasAI 自定义 Agent

## Phase 3: Skill 模板转换系统

- [ ] Task 5: 实现 MD 模板解析器
  - [ ] SubTask 5.1: 创建 `backend/packages/harness/deerflow/skills/template_parser.py`
  - [ ] SubTask 5.2: 实现 Jinja2 变量提取 `{{variable}}`
  - [ ] SubTask 5.3: 实现区块提取 `{% section %}`
  - [ ] SubTask 5.4: 实现变量类型推断（字符串、数字、日期、列表等）
  - [ ] SubTask 5.5: 实现模板结构分析（标题、段落、列表、表格）

- [ ] Task 6: 实现 Skill 生成器
  - [ ] SubTask 6.1: 创建 `backend/packages/harness/deerflow/skills/skill_generator.py`
  - [ ] SubTask 6.2: 生成 SKILL.md 文件（包含 frontmatter 和内容）
  - [ ] SubTask 6.3: 生成 skill.yaml 元数据
  - [ ] SubTask 6.4: 创建支持文件目录结构（references/, templates/, scripts/, assets/）
  - [ ] SubTask 6.5: 实现安全扫描（复用现有 skill_evolution 机制）

- [ ] Task 7: 创建模板转换 API
  - [ ] SubTask 7.1: 在 Gateway 中添加 `/api/skills/convert-template` 端点
  - [ ] SubTask 7.2: 实现文件上传处理
  - [ ] SubTask 7.3: 实现模板转换逻辑（调用解析器和生成器）
  - [ ] SubTask 7.4: 实现转换结果返回（Skill 名称、路径、变量列表）

## Phase 4: 分析报告生成 Skill

- [ ] Task 8: 创建 Report Generator Skill
  - [ ] SubTask 8.1: 创建 `skills/custom/report-generator/` 目录结构
  - [ ] SubTask 8.2: 编写 SKILL.md 主文件
  - [ ] SubTask 8.3: 创建报告模板文件 `templates/`（Markdown 模板示例）
  - [ ] SubTask 8.4: 实现数据合并脚本 `scripts/merge_data.py`
  - [ ] SubTask 8.5: 实现格式化输出脚本 `scripts/format_output.py`

- [ ] Task 9: 实现报告生成工作流
  - [ ] SubTask 9.1: 定义报告生成流程（数据获取 → 分析 → 填充 → 输出）
  - [ ] SubTask 9.2: 实现多数据源合并逻辑
  - [ ] SubTask 9.3: 实现模板变量填充（Jinja2 渲染）
  - [ ] SubTask 9.4: 实现报告格式转换（Markdown → HTML，可选 PDF）

## Phase 5: 多 Agent 协调层

- [ ] Task 10: 扩展 Lead Agent 协调能力
  - [ ] SubTask 10.1: 实现任务类型识别（问数/分析/报告/混合）
  - [ ] SubTask 10.2: 实现任务分解逻辑
  - [ ] SubTask 10.3: 实现 Agent 选择策略
  - [ ] SubTask 10.4: 实现结果聚合逻辑

- [ ] Task 11: 实现 Agent 间数据传递
  - [ ] SubTask 11.1: 定义统一的数据交换格式（JSON Schema）
  - [ ] SubTask 11.2: 实现数据格式转换器
  - [ ] SubTask 11.3: 实现中间结果缓存（基于 thread_id）
  - [ ] SubTask 11.4: 实现依赖顺序执行

## Phase 6: 测试与文档

- [ ] Task 12: 编写单元测试
  - [ ] SubTask 12.1: SQLBot MCP Server 连接测试
  - [ ] SubTask 12.2: PandasAI MCP Server 工具测试
  - [ ] SubTask 12.3: 模板解析器测试
  - [ ] SubTask 12.4: Skill 生成器测试

- [ ] Task 13: 编写集成测试
  - [ ] SubTask 13.1: 端到端问数流程测试（SQLBot）
  - [ ] SubTask 13.2: 端到端数据分析流程测试（PandasAI）
  - [ ] SubTask 13.3: 端到端报告生成流程测试
  - [ ] SubTask 13.4: 多 Agent 协作流程测试

- [ ] Task 14: 编写文档
  - [ ] SubTask 14.1: SQLBot Agent 使用文档（配置、认证、使用示例）
  - [ ] SubTask 14.2: PandasAI Agent 使用文档
  - [ ] SubTask 14.3: 模板转换使用文档（支持的语法、变量格式）
  - [ ] SubTask 14.4: 报告生成使用文档

# Task Dependencies

- [Task 3] depends on [Task 1]
- [Task 4] depends on [Task 2]
- [Task 7] depends on [Task 5, Task 6]
- [Task 8] depends on [Task 3, Task 4]
- [Task 9] depends on [Task 8]
- [Task 10] depends on [Task 3, Task 4]
- [Task 11] depends on [Task 10]
- [Task 13] depends on [Task 12]
- [Task 14] depends on [Task 13]

# Parallelizable Tasks

以下任务可以并行执行：
- Task 1 和 Task 2（MCP Server 配置）
- Task 3 和 Task 4（Agent 实现，依赖各自的 MCP Server）
- Task 5 和 Task 6（模板解析和 Skill 生成）
- Task 12 中的各子任务（单元测试）
