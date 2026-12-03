<p align="left">
  <img src="https://raw.githubusercontent.com/Joshuazhang99662200/empoweryourFinancialstatement/main/assets/brand/brand-lockup.svg" alt="Empower Your Financial Statement" width="100%">
</p>

先弄清企业卖什么、怎样收费、如何交付，再按业务实际选择收入与成本方法，逐步建立利润表、资产负债表和现金流量表。适用于经营预算、商业计划、新业务测算和资金需求分析。

## 安装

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

## 工作方式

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
assets/brand/            品牌标识与字标
tests/                   跨平台单元测试
.github/workflows/ci.yml 自动检查
```

```bash
python -m unittest discover -s tests -v
```

GitHub Actions 检查输入缺失与零值、成本模式冲突、表单覆盖保护、公式写入和业务路由；托管 CI 不运行 Excel COM。原生三表验证应在安装 Excel 的 Windows 环境执行。

MIT License。
