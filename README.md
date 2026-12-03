# MO-print-point

用 MATLAB 或 Origin 把光谱数据绘成科研折线图，同时交付可追溯的原生工程、可改字的 PowerPoint 和适合插入论文的整页 EMF。技能调用名为 `$mo-print-point`。

![两条合成透射光谱，Origin 原谱示例](docs/figures/origin-raw.png)

*图中两条曲线均为合成数据。* [下载 Origin 原谱 EMF](docs/figures/origin-raw.emf) · [查看 MATLAB 7 点平滑示例](docs/figures/matlab-sg7.png) · [下载 MATLAB EMF](docs/figures/matlab-sg7.emf)

## 开始使用

在 GitHub 上选择 **Code → Download ZIP**，或用 `git clone https://github.com/LeiHaot/MO-print-point.git` 获取项目。解压或克隆后，从包含 `README.md` 的目录执行以下命令。

在 64 位 Windows 桌面准备 Python 3.11、Times New Roman、支持 SVG 的桌面 Microsoft PowerPoint，以及要使用的绘图软件。验收环境使用 Origin 2025b 和 MATLAB R2026a。选择 Origin 时需要有效许可，首次手动启动并完成设置，同时确认 `Origin.Application` COM 已注册。选择 MATLAB 时，可使用 PATH 中的 `matlab`、设置 `MATLAB_EXE`，或使用已注册的 `Matlab.Application.Single` COM。导出整页 EMF 需要桌面 PowerPoint。

使用 Codex 时，将完整的 `mo-print-point` 文件夹复制到当前客户端读取的个人技能目录，例如 `~/.agents/skills/`。如果你已配置 `$CODEX_HOME/skills`，沿用该目录并只保留一个可发现的安装。也可以从 PowerShell 直接运行绘图脚本。在仓库根目录创建虚拟环境，使用同一个解释器安装依赖并运行示例：

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe -X utf8 .\mo-print-point\scripts\plot_spectra.py .\示例\绘图配置.json .\out\origin-raw
.\.venv\Scripts\python.exe -X utf8 .\mo-print-point\scripts\plot_spectra.py .\示例\MATLAB7点.json .\out\matlab-sg7
```

每次使用新的输出目录。MATLAB 普通批处理启动不稳定时，可在当前 PowerShell 中设置 `$env:MENTOR_MATLAB_TRANSPORT = 'com'` 后再运行。

也可以把 CSV 或 TSV 交给 Codex，直接说：“用 `$mo-print-point`，选 MATLAB，对这两条光谱做 7 点平滑。横轴是波长（nm），纵轴是透射率（dB）。”如果本次未指定软件，技能会先让你选择 MATLAB 或 Origin。对光谱，未明确处理方式时会询问“不平滑、平滑（Codex 决定）、平滑自定义、平滑 5 点、平滑 7 点”。自定义示例见 [15 点配方](示例/平滑15点.json)。

## 成品怎么用

| 文件 | 用途 |
| --- | --- |
| `figure.opju` 或每个面板的 `panel-N.fig` | 在原软件中检查数据和坐标。平滑时可对照原始列与实际绘制列。 |
| `figure.pptx` | 点选并修改系列名、横轴和纵轴的完整标题。曲线和刻度保存在 SVG 底图中。 |
| `figure.emf` 或 `figure-1.emf`、`figure-2.emf` 等 | 每页一张完整矢量图，包含标题、图例、刻度和曲线。 |
| `processing.json` | 记录软件、平滑方法、窗口、阶数、边界处理、列来源和 EMF 文件顺序。 |

在 PowerPoint 中改好标题或图例并保存后，运行 `.\.venv\Scripts\python.exe .\mo-print-point\scripts\emf_export.py .\edited.pptx .\out\edited-emf`，即可得到带有新文字的 EMF。

## 绘图约定与验收

两轴各使用 5–7 个等距主刻度并标出两端，字体为 Times New Roman。单图优先让谱线主体处于绘图区上三分之一并保留深谷。共刻度比较优先保持轴限和刻度一致。需要换算单位时，坐标数值和标题应同时更新。

平滑使用居中二阶 Savitzky–Golay，按连续有效段独立计算，段的两端采用包含端点的反射。窗口为至少 5 点的奇数，各有效段均须容得下。强窄峰附近可能产生过冲，读取峰位或峰高时应核对原谱。

运行 `.\.venv\Scripts\python.exe -B -X utf8 -m unittest discover -s tests -v` 可执行 14 项回归。桌面 Origin 五种处理路径可另外运行 `tests/verify_origin_v2.py 新输出目录`。进一步参见 [v3 发布说明](docs/release-v3.md) 和 [技能与配方说明](mo-print-point/SKILL.md)。

如果 Origin 无法启动，先在桌面手动打开一次，再用 `[bool][type]::GetTypeFromProgID('Origin.Application')` 检查 COM 注册。可以运行 `.\.venv\Scripts\python.exe -m pip check` 确认当前解释器的依赖。

## 从 v2 升级

v2 的配置和说明仍可在 [v2 历史提交](https://github.com/LeiHaot/MO-print-point/tree/6d0a6aefbbb639d706756194d5728e11b25d0e58) 查阅。沿用 v2 批处理配方时，在顶层补充 `"backend": "origin"` 并保留本次的 `smoothing` 选择。当前分支的示例均在 [`示例/`](示例/) 中。
