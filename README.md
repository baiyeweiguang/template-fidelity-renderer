# Template Fidelity Renderer

面向项目申请书、基金本子、软件需求书、技术方案、合同和论文等正式文档的半结构化 DOCX 模板理解、内容写入与保真验收 Skill。

它把甲方提供的 DOC/DOCX 作为输出底稿，综合读取 Word 样式、直接格式、Section、页眉页脚、示例文字、正文格式说明和 Word 批注，编译出可审计的 `template_spec.yaml`。其他 Documents Skill 可以专注写作，再通过不携带展示格式的 Content IR 接入本 Skill 完成最终排版。

## 核心流程

```text
Client DOC/DOCX
    → Template Preflight
    → Evidence + Template Spec
    → Markdown/DOCX Content IR
    → Reference-block Filling
    → Mechanical Validation
    → PDF Render + Visual Review
```

主要能力：

- 解析 `docDefaults → basedOn → Named Style → direct formatting` 样式级联
- 正确读取 `w:rFonts/@w:eastAsia`、中文字号、固定行距、缩进和页边距
- 从正文格式说明和 Word 批注提取规则，并保留 evidence、priority、confidence 和 provenance
- 识别标题、正文、表头、表体、题注、目录、页眉页脚和页码等语义角色
- 使用模板中的 reference paragraph 克隆新增内容
- 检查插入内容的有效格式及 styles、numbering、settings、header/footer 漂移
- 继续复用原有字段刷新、PDF 渲染、视觉 diff 和 delivery gate

## 安装到 ChatGPT / Codex

仓库已经按 ChatGPT Plugin 标准打包：

```text
.codex-plugin/plugin.json
skills/template-fidelity-renderer/SKILL.md
```

仓库包含可由 GitHub 添加的 marketplace。在 Codex CLI 或 ChatGPT/Codex 桌面端所带的 CLI 中运行：

```bash
codex plugin marketplace add baiyeweiguang/template-fidelity-renderer
codex plugin add template-fidelity-renderer@template-fidelity-renderer-marketplace
```

随后重启桌面端，并在新对话中调用 `@template-fidelity-renderer`。ChatGPT 网页端不会读取本机或远程容器中的 marketplace 配置；若需直接出现在网页公共 Plugins Directory，需要通过 OpenAI Platform 提交并完成审核。

如果只需要在 Codex CLI / IDE 中安装独立 Skill：

```bash
python ~/.codex/skills/.system/skill-installer/scripts/install-skill-from-github.py \
  --repo baiyeweiguang/template-fidelity-renderer \
  --path skills/template-fidelity-renderer \
  --name template-fidelity-renderer
```

安装完成后，在下一轮对话中使用 `$template-fidelity-renderer`。

## 快速使用

先编译模板约束：

```bash
python skills/template-fidelity-renderer/scripts/template_preflight.py TEMPLATE.docx \
  --output-dir /tmp/template-preflight
```

旧版 `.doc` 也可以直接输入，原文件保持只读，转换结果写入输出目录。

把其他写作流程生成的 Markdown 或 DOCX 转成 Content IR：

```bash
python skills/template-fidelity-renderer/scripts/content_ir.py from-markdown draft.md --output content_ir.json
python skills/template-fidelity-renderer/scripts/content_ir.py from-docx authored.docx --output content_ir.json
```

按模板 reference block 写入并验证：

```bash
python skills/template-fidelity-renderer/scripts/fill_content_ir.py /tmp/template-preflight/template_spec.yaml \
  --content content_ir.json \
  --anchor-text "正文锚点" \
  --insert after \
  --output working.docx \
  --report working.content-fill.json

python skills/template-fidelity-renderer/scripts/validate_template_contract.py \
  /tmp/template-preflight/template_spec.yaml working.docx \
  --insertion-report working.content-fill.json \
  --report working.contract-verify.json
```

完整工作流、保真边界和已有占位符、书签、内容控件、表格循环、图片替换路线见 [SKILL.md](skills/template-fidelity-renderer/SKILL.md)。

## 测试

```bash
python skills/template-fidelity-renderer/scripts/run_template_understanding_tests.py
python skills/template-fidelity-renderer/scripts/run_regression_tests.py --workdir /tmp/template-fidelity-regression
```

## 依赖与交付边界

- Python 3.10+；核心 DOCX 功能使用 `python-docx` 和 `PyYAML`
- 旧版 `.doc` 转换及 PDF 渲染建议安装 LibreOffice
- PDF 检查建议安装 Poppler
- 模板所需中文字体必须在渲染环境中合法安装；缺失字体会保留为交付风险
- 表格和图片使用显式 `table_loops` / `image_fields` 映射，不做未经确认的自动猜测

本项目衍生自万涂幻象工具箱中的 `template-fidelity-renderer`。来源与新增实现说明见 [NOTICE.md](NOTICE.md)，许可条件见 [LICENSE](LICENSE)。

## 微信赞赏

项目永久免费使用。如果它帮到了你，欢迎[请原作者祥瑞喝杯咖啡](https://pay.xiangruiai.com/?project=template-fidelity-renderer)。赞赏完全自愿，不解锁任何功能。
