# Checklist

## Phase 1: MCP Server 集成

- [ ] SQLBot MCP Server 配置已添加到 `extensions_config.json`（SSE 协议）
- [ ] SQLBot 环境变量已配置（SQLBOT_HOST、SQLBOT_USERNAME、SQLBOT_PASSWORD）
- [ ] SQLBot MCP Server 连接验证通过
- [ ] SQLBot 认证信息缓存机制已实现
- [ ] PandasAI MCP Server 目录结构已创建
- [ ] PandasAI MCP Server 骨架已实现
- [ ] 多 LLM 支持已实现（DeepSeek、Qwen、MiniMax、OpenAI）
- [ ] analyze_data 工具正常工作
- [ ] visualize_data 工具正常工作
- [ ] PandasAI MCP Server 配置已添加到 `extensions_config.json`
- [ ] PandasAI MCP Server 启动脚本已编写

## Phase 2: 自定义 Agent 实现

- [ ] SQLBot Sub-Agent 文件已创建
- [ ] SQLBot Agent 系统提示词已定义（包含认证流程）
- [ ] SQLBot Agent 认证缓存已实现
- [ ] SQLBot Agent 已在 `config.yaml` 中注册
- [ ] PandasAI Sub-Agent 文件已创建
- [ ] PandasAI Agent 系统提示词已定义
- [ ] PandasAI Agent 工具绑定正确
- [ ] PandasAI Agent 已在 `config.yaml` 中注册

## Phase 3: Skill 模板转换系统

- [ ] MD 模板解析器已实现
- [ ] Jinja2 变量提取功能正常（`{{variable}}`）
- [ ] 区块提取功能正常（`{% section %}`）
- [ ] 变量类型推断功能正常
- [ ] 模板结构分析功能正常
- [ ] Skill 生成器已实现
- [ ] SKILL.md 文件生成正确
- [ ] skill.yaml 元数据生成正确
- [ ] 支持文件目录结构创建正确
- [ ] 安全扫描已集成
- [ ] 模板转换 API 端点已添加
- [ ] 文件上传处理正常
- [ ] 模板转换逻辑正确
- [ ] 转换结果返回格式正确

## Phase 4: 分析报告生成 Skill

- [ ] Report Generator Skill 目录结构已创建
- [ ] SKILL.md 主文件已编写
- [ ] 报告模板文件已创建
- [ ] 数据合并脚本已实现
- [ ] 格式化输出脚本已实现
- [ ] 报告生成工作流已定义
- [ ] 多数据源合并逻辑正常
- [ ] 模板变量填充功能正常（Jinja2 渲染）
- [ ] 报告格式转换功能正常（Markdown → HTML）

## Phase 5: 多 Agent 协调层

- [ ] 任务类型识别功能正常（问数/分析/报告/混合）
- [ ] 任务分解逻辑正确
- [ ] Agent 选择策略合理
- [ ] 结果聚合逻辑正确
- [ ] 统一数据交换格式已定义（JSON Schema）
- [ ] 数据格式转换器已实现
- [ ] 中间结果缓存功能正常
- [ ] 依赖顺序执行功能正常

## Phase 6: 测试与文档

- [ ] SQLBot MCP Server 连接测试通过
- [ ] PandasAI MCP Server 工具测试通过
- [ ] 模板解析器单元测试通过
- [ ] Skill 生成器单元测试通过
- [ ] 端到端问数流程测试通过（SQLBot）
- [ ] 端到端数据分析流程测试通过（PandasAI）
- [ ] 端到端报告生成流程测试通过
- [ ] 多 Agent 协作流程测试通过
- [ ] SQLBot Agent 使用文档已完成
- [ ] PandasAI Agent 使用文档已完成
- [ ] 模板转换使用文档已完成
- [ ] 报告生成使用文档已完成
