<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/brand/brand-lockup-dark.svg" />
    <img src="assets/brand/brand-lockup.svg" alt="Empower Your Financial Statement" width="760" />
  </picture>
</p>

<p align="center">
  <a href="https://github.com/Joshuazhang99662200/empoweryourFinancialstatement/stargazers"><img src="https://img.shields.io/github/stars/Joshuazhang99662200/empoweryourFinancialstatement?style=flat-square&color=6c805d" alt="GitHub stars" /></a>
  <img src="https://img.shields.io/badge/Agent%20Skill-financial--statement-6c805d?style=flat-square" alt="Agent Skill" />
  <img src="https://img.shields.io/badge/Output-Three%20Statements-6c805d?style=flat-square" alt="Output" />
  <img src="https://img.shields.io/badge/License-MIT-6c805d?style=flat-square" alt="MIT License" />
</p>

<details name="readme-language">
<summary><strong>English</strong></summary>

**Build a linked three-statement forecast from the way your business operates.**

Use this Agent Skill for operating budgets, business plans, new ventures, and funding analysis. It asks what you sell, how you charge, and how you deliver. It then selects revenue and cost models, works through missing assumptions with you, and builds an income statement, balance sheet, and cash flow statement with editable inputs.

## What you can do

- **Plan a new venture.** Identify business lines, sales volumes, prices, costs, and the cash needed to open.
- **Build an operating budget or forecast.** Start with historical statements and operating data, choose which inputs to vary, and generate three linked statements.
- **Estimate funding needs.** See how financing, capital contributions, cash shortfalls, and key operating assumptions affect cash balances.

## How it works

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/diagrams/modeling-workflow-en-dark.svg" />
    <img src="assets/diagrams/modeling-workflow-en.svg" alt="Three-statement forecast workflow from business inputs to Excel recalculation and audit" width="1000" />
  </picture>
</p>

The agent asks questions about the business, records where each input came from, and chooses the modeling methods. The bundled calculator fills in the template, recalculates the workbook, and runs checks for supported cases. More complex businesses require additional schedules and the same reconciliation checks. The schedules should reflect how the business operates.

## Modeling approach

1. Break the business into lines and identify the drivers of volume, unit price, cost, and capacity.
2. Ask for missing information in stages. Track historical actuals, user plans, unknowns, and estimates the user has authorized separately.
3. Link staffing costs, working capital, depreciation, taxes, financing, and the cash roll-forward.
4. Deliver the three statements with formulas intact, supporting evidence for inputs, a change log, and reconciliation results.

| Cost method | Main drivers |
|---|---|
| Manufacturing and food production | Materials, labor hours and rates, variable and fixed overhead |
| Software and technology | Deployment, cloud services, APIs, data, support, and channel fees |
| Project services | Project count, person-days, daily rates, and subcontracting |
| Resale | Purchases, logistics, warehousing, and other direct costs |
| Gross margin | Revenue for the business line and an explicitly supplied gross margin |

The method library maps 181 input fields. For restaurants, it separates dine-in and delivery sales and accounts for platform fees and how payments settle. User data stays in the current task directory, separate from the Skill files.

## Getting started

Install the entire repository as one Skill. The entry point is `SKILL.md` at the root. The interface configuration lives in `agents/openai.yaml`.

**Codex on Windows PowerShell**

```powershell
git clone https://github.com/Joshuazhang99662200/empoweryourFinancialstatement.git "$env:USERPROFILE\.codex\skills\empoweryourfinancialstatement"
```

**macOS and Linux**

```bash
git clone https://github.com/Joshuazhang99662200/empoweryourFinancialstatement.git ~/.codex/skills/empoweryourfinancialstatement
```

For other hosts that support Agent Skills, place the repository in the host's skills directory. Reload the skill list and try this prompt.

```text
Use $empoweryourfinancialstatement. Ask me about my business first, then choose the modeling methods and build a three-statement forecast.
```

For example, try “I'm opening a restaurant with dine-in and delivery. Walk me through the forecast one step at a time.” You can also provide existing statements and operating inputs. The agent reuses information you have already supplied.

## Bundled calculator

The runner requires Python 3.10+ and uses only the standard library. Form generation, input validation, and draft creation work across platforms. Native recalculation requires **Windows PowerShell and Microsoft Excel**. The host agent handles the conversation. The scripts make no calls to language models or external services.

```bash
python scripts/forecast.py form --base-year 2026 --years 3 --output work/inputs.json
python scripts/forecast.py validate-input --input assets/example-input.json
python scripts/forecast.py prepare --input assets/example-input.json --output work/forecast-draft.xlsx
```

Run the full calculation and audit on Windows.

```powershell
python scripts/forecast.py run --input assets/example-input.json --output work/forecast.xlsx
```

The `prepare` command creates a draft that still needs recalculation. A forecast qualifies as verified only after native recalculation finishes and `status` in the matching `.audit.json` file is `passed`. The sample inputs describe a fictional manufacturer.

The template supports 1–5 consecutive years, up to 3 product lines, and one parameter set per cost category. Monthly forecasts, multiple channels sharing a cost category, and complex investment schedules require extensions based on the method library and independent validation. The agent flags missing schedules. Dividing annual totals by 12 does not produce a monthly forecast.

Verify tax rates, incentives, and eligibility for the company's jurisdiction and forecast period. The template makes no permanent assumptions about tax treatment. Disclose financing, capital contributions, and cash shortfalls separately.

## Repository layout and validation

```text
SKILL.md                 Skill entry point and routing
agents/openai.yaml       Name, description, and default prompt
references/              Methods, input catalog, and validation rules
scripts/                 Input handling, template population, Excel recalculation, and audit
assets/                  Blank template and fictional inputs
assets/brand/            Circular logo and light and dark wordmarks
assets/diagrams/         Modeling workflow diagrams
tests/                   Cross-platform unit tests
.github/workflows/ci.yml Automated checks
```

```bash
python -m unittest discover -s tests -v
```

GitHub Actions tests missing and zero inputs, conflicting cost methods, protection against overwriting forms, formula insertion, and business routing. Hosted CI does not run Excel COM. Run native three-statement validation on Windows with Excel installed.

This project uses the [MIT License](LICENSE).

</details>

<details name="readme-language" open>
<summary><strong>简体中文</strong></summary>

**从真实商业模式，到一套可调参数、相互勾稽的财务三表。**

面向经营预算、商业计划、新业务测算与资金需求分析的 Agent Skill。先理解企业卖什么、怎样收费、如何交付，再选择收入和成本方法、补齐关键假设，逐步建立利润表、资产负债表和现金流量表。

## 能做什么

- **新业务测算**：围绕实际经营方式识别业务线、数量价格、成本与开业资金。
- **经营预算与预测**：复用已有历史报表和经营信息，逐步确定可调参数并生成联动三表。
- **资金需求分析**：识别融资、资本投入、现金缺口与关键经营假设对现金的影响。

## 如何运作

<p align="center">
  <picture>
    <source media="(prefers-color-scheme: dark)" srcset="assets/diagrams/modeling-workflow-dark.svg" />
    <img src="assets/diagrams/modeling-workflow.svg" alt="三表财务预测架构：业务输入、交互建模、三表交付与审计" width="1000" />
  </picture>
</p>

Agent 负责理解业务与交互问答、记录参数来源、选择建模方法；随附计算器负责在模板适用范围内执行填参、重算和审计。复杂业务需扩展排表并通过同等勾稽验证，不能为了适应模板改变商业模式。

## 建模方法

1. 根据商业模式拆分业务线，选择数量、单价、成本和产能驱动。
2. 逐步询问缺失信息，区分历史实际、用户计划、未知项和获得授权的推算。
3. 接入人员费用、营运资本、资产折旧、税费、融资和现金滚动。
4. 输出保留公式的三表、输入依据、变更记录和勾稽审计。

| 成本方法 | 主要动因 |
|---|---|
| 制造与食品制作 | 材料、工时人工、变动及固定制造费用 |
| 软件与技术 | 部署、云服务、API/数据、支持与通道费 |
| 项目服务 | 项目数、人天、人天单价与外采 |
| 转售 | 采购、物流仓储及其他直接成本 |
| 毛利率法 | 对应业务收入与明确给定的毛利率 |

方法库包含181个输入字段的映射，以及餐厅堂食与外卖的渠道拆分、平台扣费与回款口径。用户数据保存在本次任务目录，不写入技能资产。

## 开始使用

将整个仓库作为一个 Skill 安装，入口为根目录 `SKILL.md`，界面配置为 `agents/openai.yaml`。

Codex / Windows PowerShell：

```powershell
git clone https://github.com/Joshuazhang99662200/empoweryourFinancialstatement.git "$env:USERPROFILE\.codex\skills\empoweryourfinancialstatement"
```

macOS / Linux：

```bash
git clone https://github.com/Joshuazhang99662200/empoweryourFinancialstatement.git ~/.codex/skills/empoweryourfinancialstatement
```

其他支持 Agent Skills 的宿主可将本仓库放入对应的技能目录。重新加载技能列表后，在聊天中使用：

```text
使用 $empoweryourfinancialstatement，先通过交互式问题了解我的业务，再选择建模方法并生成财务预测三表。
```

例如：“我准备开一家堂食与外卖兼营的餐厅，帮我逐步测算。”也可以直接提供已有三表与经营参数。已经提供的信息会继续复用。

## 随附计算器

Python 3.10+，运行器只使用标准库。表单生成、输入校验和草稿生成可跨平台运行；完成原生重算需要 **Windows PowerShell 与 Microsoft Excel**。对话由宿主 Agent 执行，脚本自身不连接大模型或外部服务。

```bash
python scripts/forecast.py form --base-year 2026 --years 3 --output work/inputs.json
python scripts/forecast.py validate-input --input assets/example-input.json
python scripts/forecast.py prepare --input assets/example-input.json --output work/forecast-draft.xlsx
```

Windows 上完整计算与审计：

```powershell
python scripts/forecast.py run --input assets/example-input.json --output work/forecast.xlsx
```

`prepare` 生成尚待重算的草稿；只有原生重算完成且同名 `.audit.json` 的 `status` 为 `passed`，才能作为已验证的三表交付。随附输入是虚构制造企业示例。

现成模板支持连续1—5个年度、最多3条产品线、每类成本一组参数。月度模型、多渠道共用同类成本或复杂投资批次需要按方法库扩展并独立验证。Agent 会指出排表缺口，不把年度除以12充作月度预测。

税率、优惠条件及适用主体需要按企业所在地和预测期间核实；模板不内置长期有效的税务结论。融资、资本投入和现金缺口必须分别披露。

## 目录与验证

```text
SKILL.md                 技能入口与路由
agents/openai.yaml       名称、描述与默认调用提示
references/              方法库、参数目录和校验口径
scripts/                 输入、填参、原生重算与审计
assets/                  空白模板与虚构输入
assets/brand/            圆形品牌标识、浅色与深色字标
assets/diagrams/         模块化建模架构图
tests/                   跨平台单元测试
.github/workflows/ci.yml 自动检查
```

```bash
python -m unittest discover -s tests -v
```

GitHub Actions 检查输入缺失与零值、成本模式冲突、表单覆盖保护、公式写入和业务路由；托管 CI 不运行 Excel COM。原生三表验证应在安装 Excel 的 Windows 环境执行。

本项目采用 [MIT License](LICENSE)。

</details>
