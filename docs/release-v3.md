# MO-print-point v3 发布说明

v3 为原有 Origin 流程新增 MATLAB 原生绘图、两种软件共用的交互选择，以及完整 EMF 导出。使用 v2 光谱配方做批处理时，请在顶层加入 `"backend": "origin"`；迁移到 MATLAB 时改为 `"backend": "matlab"`。保留本次所需的 `smoothing` 配置。交互调用可当场选择。

## 新增与修复

- MATLAB 在原软件中计算平滑，FIG 的 `UserData.data` 保留输入和绘制列。真实曲线保留系列名称，空白图例使用独立同色线样，以免 MATLAB 用空标签改写曲线的 `DisplayName`。
- 图例名称和两轴标题可直接在 PowerPoint 改字。按最终幻灯片逐页导出 EMF，改字后可重新导出。导出器会拒收含位图曲线底图的反例，并在文件名冲突时保护已有 EMF。
- 两种软件均支持原谱、自动选窗、自定义窗口和 5 / 7 点预设。自动选窗记录点数和理由。PPT 与原生工程使用同一组实际绘制数据。

## 实测范围

| 项目 | 结果 |
| --- | --- |
| MATLAB 原生重开 | 六套图的 18 份 FIG 全部通过；逐条核对 64 条曲线、75,440 对采样及其原始列与绘制列。 |
| 平滑数值 | MATLAB 与独立二阶计算最大差为 1.46 × 10⁻¹¹ counts。一条 1,650 点曲线与 Origin 原生 7 点结果最大差为 4.55 × 10⁻¹³ counts。 |
| PowerPoint 编辑 | 六份 PPTX 共十页，实际修改并还原 100 个 Times New Roman 轴标题及系列名文本框。 |
| 完整 EMF | Origin 单页和 MATLAB 双页共 20 条曲线、17,920 个顶点逐点核对，同时检查曲线色、图例短线、标题和 Windows GDI 重放。去掉 SVG、只保留 PNG 曲线底图的测试副本被拒收。 |
| 自动回归 | 14 项通过，包含软件选择、平滑、坐标、PPT 和 EMF 位图反例。 |

上述定量结果来自发布前桌面验收。仓库中的两张示例使用另附的合成数据，可按 README 的命令独立复现。

例如，在 MATLAB 中从仓库根目录打开 7 点示例，可直接读取第一条曲线的实际绘制值，并与同一 FIG 保留的两列数据对照：

```matlab
f = openfig(fullfile('out','matlab-sg7','panel-1.fig'));
curve = findobj(f,'Type','line','Tag','series-1');
assert(isscalar(curve));
assert(isequaln(curve.YData(:), f.UserData.data.smooth_1(:)));
disp(f.UserData.data(1:5, {'X','raw_1','smooth_1'}));
```

## 已知限制

- 在一台 R2026a Windows 机器上，普通 `-batch` 曾在无图会话中因访问冲突退出；独立 COM 冷启动也曾失败。成功启动专用 COM 会话后完成了全部 FIG 重开。机器级启动故障的根因尚未确定。
- 大量系列使用外置单列图例时，页面可能变高。样图比较时要留意页高与图内可用空白。
- 本次完整 EMF 通过 Windows 桌面 PowerPoint 导出和 Windows GDI 验证。其他办公软件或操作系统的渲染尚未纳入此次验收。
