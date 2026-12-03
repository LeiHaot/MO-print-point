# MO-print-point

在 Windows 上从 CSV 或 TSV 生成导师版光谱图和科研折线图。一次绘图同时生成可编辑的 Origin 工程和 PowerPoint 矢量图。Codex 调用名为 `$mo-print-point`，界面显示 **MO-print-point**。也可直接从 PowerShell 运行绘图脚本。

## 下载

先登录拥有该私有仓库访问权限的 GitHub 账户。

- **Git**：在 PowerShell 执行 `git clone https://github.com/LeiHaot/MO-print-point.git`，然后执行 `Set-Location .\MO-print-point`。
- **ZIP**：在仓库首页选择 **Code → Download ZIP**，解压后进入包含本 README 的目录，例如 `Set-Location .\MO-print-point-main`。

两条路线都提供同样的技能、Python 脚本和合成输入。下文命令均在此目录执行。

## 硬性环境要求

| 生成文件所需 | 检查方式 |
| --- | --- |
| **64 位 Windows 桌面环境** | 在目标电脑上运行下面的 PowerShell 命令。绘图需要启动 Windows COM 桌面服务器。 |
| **Origin 或 OriginPro 桌面版** | 安装后用有效许可启动一次并完成首次设置。须注册并允许启动 `Origin.Application` COM。原谱和原生平滑都需要 Origin。 |
| **64 位 CPython 3.11** | 用它创建项目虚拟环境，执行下面的 Python 版本和位数检查。 |
| **Times New Roman** | 安装 Windows 字体，在下面检查 Matplotlib 是否能找到字体。 |
| **Python 依赖** | 在同一虚拟环境安装 [requirements.txt](requirements.txt) 中锁定的 pywin32、Matplotlib、python-pptx、Pillow 和 lxml。 |

**查看和编辑 PPTX** 需要支持 SVG 的桌面 Microsoft PowerPoint，生成 PPTX 只用 Python。**在对话中使用 `$mo-print-point`** 需要 Codex，直接运行脚本只需上表的环境。

## 安装和检查依赖

在 PowerShell 创建虚拟环境。若系统用 `py -3.11` 启动 3.11，把第一行的 `python` 换成 `py -3.11`。

```powershell
python -m venv .venv
$plotPython = (Resolve-Path .\.venv\Scripts\python.exe).Path
& $plotPython -m pip install -r .\requirements.txt
& $plotPython -m pip check
& $plotPython -c "import struct, sys, win32com.client, matplotlib, pptx, PIL, lxml; from matplotlib.font_manager import findfont; print(sys.version); print(8 * struct.calcsize('P'), 'bit'); print(findfont('Times New Roman', fallback_to_default=False))"
[bool][type]::GetTypeFromProgID('Origin.Application')
```

最后一行应返回 `True`。它只检查 COM 注册。下面的烟测会实际启动 Origin。

## 用合成数据出图

示例 CSV 的表头为 `lambda_nm,A_dB,B_dB`。每行有一个波长及两个系列的测量值，第二个系列中留了一个缺测段。两份 JSON 配方共用同一 CSV，文件路径相对于各自的 JSON。下面每次使用新的输出目录。

```powershell
$run = Join-Path 'build' (Get-Date -Format 'yyyyMMdd-HHmmss-fff')
& $plotPython -B -X utf8 .\mo-print-point\scripts\plot_spectra.py .\examples\spectrum-raw.json (Join-Path $run 'raw')
& $plotPython -B -X utf8 .\mo-print-point\scripts\plot_spectra.py .\examples\spectrum-sg7.json (Join-Path $run 'sg7')
Get-ChildItem $run -Recurse -File | Select-Object Name, Length
```

每个输出目录包含以下文件。

| 文件 | 怎样查看和编辑 |
| --- | --- |
| `figure.opju` | 在 Origin 中编辑工作表、图层、线条、轴和刻度。原谱示例有 X 和两列原始 Y。平滑示例还有两列 SG 7，图层引用平滑列。Origin 图例保留色线，系列名可在工作表查看。 |
| `figure.pptx` | 在 PowerPoint 中分别点选 **Core A**、**Core B** 和两个轴标题改字。线样是原生连接线。曲线、轴框和刻度在内嵌 SVG 中。 |
| `processing.json` | 查看实际处理方式、窗口、理由和系列来源。平滑版还记录原始、绘制曲线各自的最高采样点。 |
| `panel-1.svg`、`panel-1.png` | 独立矢量底图与兼容预览。多面板会依次编号。 |

改动测量数据或 Origin 轴限后，用更新的配方和新的输出目录重新生成 PPTX。两个文件是独立工件。

## 安装到 Codex

将仓库中的完整 `mo-print-point` 目录复制到用户级技能目录。当前 Codex 使用 `~/.agents/skills`。如果你的客户端已从 `$CODEX_HOME/skills` 或 `~/.codex/skills` 发现本机技能，使用它实际读取的目录，并只安装一份。升级同类旧技能时，先在可扫描路径之外保留备份，确认新包可用后再移走旧注册，避免两个技能同时匹配。

```powershell
$skillRoot = Join-Path $env:USERPROFILE '.agents\skills'
New-Item -ItemType Directory -Path $skillRoot -Force | Out-Null
$target = Join-Path $skillRoot 'mo-print-point'
if (Test-Path -LiteralPath $target) { throw "Skill already exists: $target" }
Copy-Item -LiteralPath .\mo-print-point -Destination $target -Recurse
Get-Item -LiteralPath (Join-Path $target 'SKILL.md')
```

在新 Codex 对话输入下面这条，附上 CSV 或给出本机文件位置。将 `$plotPython` 的实际解释器路径告诉 Codex，或让它使用仓库中的 `.venv`。

> 用 $mo-print-point 画这组光谱。X 是 lambda_nm，单位 nm。A_dB 和 B_dB 是透射，单位 dB。请用 7 点平滑，给我 Origin 工程和 PPT。

## 用自己的数据

复制 [原谱 JSON](examples/spectrum-raw.json)，调整 `file`、`x`、`xlabel`、`ylabel` 和 `series`。一个面板可用同一 X 列绘制多条 Y。其他表格可先把所需列导出为 UTF-8 CSV。TSV 在面板加 `"delimiter": "\t"`。任一 X 值须为有限数值，Y 的空白、`--`、`NA`、`NaN` 视为缺测。坐标单位转换时同时转换数值并更新标题。可给面板设定 `xlim`、`ylim`，或用 `xticks`、`yticks` 提供含端点的完整等距刻度。跨图比较可在同单位下设置 `share_x` 和 `share_y`。

| 本次选择 | 顶层的 `smoothing` 对象 |
| --- | --- |
| 不平滑 | `{"mode":"none"}` |
| 平滑（Codex 决定） | `{"mode":"auto","purpose":"peaks"}`，也可用 `overview`。Codex 可同时提供 `window` 和选择理由 `reason`。 |
| 平滑自定义 | `{"mode":"custom","window":11}` |
| 平滑 5 点 | `{"mode":"5"}` |
| 平滑 7 点 | `{"mode":"7"}` |

未指定时，Codex 会在光谱出图前询问。终端交互时也能从菜单选择，无交互时把选项写进 JSON 再执行。普通折线图可写 `"kind":"line"`。平滑由 Origin 的 Smooth 完成，采用二阶 Savitzky–Golay、反射边界，窗口是至少 5 的奇数。每段连续有效值都须容纳整个窗口，缺测间断保留，输入文件和工作表中的原始列保留。

## 验收与排查

```powershell
& $plotPython -B -X utf8 -m unittest discover -s tests -v
& $plotPython -B -X utf8 .\tests\verify_origin_v2.py (Join-Path $run 'native-verification')
```

第一条测试选择、坐标和 PPTX 结构，运行时不启动 Origin 或 PowerPoint。第二条运行全部五种处理选择，在 Origin 里重开 OPJU，验证原始列、曲线引用、平滑数值与缺测断点，并把 PPTX 中的 SVG 曲线坐标反算回数据，核对图例和轴标题文本框。要检验桌面渲染和实际编辑，打开两份烟测 PPTX，改写一个系列名和两个轴标题，确认曲线和刻度位置稳定。

- **Origin 找不到、拒绝访问或无法启动**：确认在 Windows 桌面能手动打开 Origin、许可可用且 COM 注册存在。受限会话可能禁止启动 Office 或 Origin COM。保存其他 Origin 工作后，关闭此前的自动化实例，再从有正常桌面权限的 PowerShell 重试。
- **找不到 Python 库或字体**：用同一个 `$plotPython` 安装、检查、执行。根据字体检查恢复 Windows 的 Times New Roman。
- **提示选择平滑、窗口太宽或输出目录已存在**：补全 JSON，缩小窗口、检查短缺测段或选原谱，并给每次输出一个新目录。
- **PPTX 显示兼容预览或打开受保护视图**：用支持 SVG 的桌面 PowerPoint 打开自己的本地生成件。若组织策略允许，可用 PowerPoint 的界面启用编辑以验证文本框。

## 实现参考

- 官方 Skill Creator 的目录组织与校验方式。Apache-2.0。[技能说明](https://github.com/openai/skills/blob/main/skills/.system/skill-creator/SKILL.md) · [许可](https://github.com/openai/skills/blob/main/skills/.system/skill-creator/LICENSE.txt)
- 官方 Codex UI 元数据规范。采用显示名、带 `$mo-print-point` 的默认 prompt 和默认自动发现。Apache-2.0。[元数据规范](https://github.com/openai/codex/blob/main/codex-rs/skills/src/assets/samples/skill-creator/references/openai_yaml.md) · [许可](https://github.com/openai/codex/blob/main/LICENSE)
- Ace Sci Origin 的 Origin 与 PPT 对照验收。核对轴、曲线、图例和实际交付文件。MIT。[流程](https://github.com/hzsci/ace-sci-origin/blob/main/SKILL.md) · [许可](https://github.com/hzsci/ace-sci-origin/blob/main/LICENSE)
- Origin Publication Figure 的原始列保留、派生列和原生工程验收。仓库根目录和该技能目录均未找到许可证文件。[流程](https://github.com/Niufei12138/codex-skills/blob/main/skills/origin-publication-figure/SKILL.md)

项目源码沿用正式 Codex V2。上述资料用于结构及验收参考。
