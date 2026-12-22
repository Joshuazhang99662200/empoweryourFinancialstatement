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

<p align="center">
  <a href="./README.md">简体中文</a> · <strong>English</strong>
</p>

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
