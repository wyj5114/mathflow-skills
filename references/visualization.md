# 可视化规范（13 类图型 + 审美硬标准）

可参考任意现成科研绘图模板的样式与配色（数据图 / 示意图各一套即可）。要复刻某类图时先找现成脚本改，别从零手搓。**只借样式与骨架，数据必须来自 `results/*.json` 或 `data/`**——模板里的 `rng.normal(...)` 模拟数据只用于看效果。

## 一、图型 → 用途 → 出现章节

| 图型 | 什么时候必须用 | 论文位置 |
|---|---|---|
| 折线图 | 时间序列、收敛趋势、多方案对比 | 模型求解 / 检验 |
| 热力图 | 参数扰动分析、变量相关性矩阵 | 灵敏度分析 |
| 散点图 | 数据预处理、异常值、聚类效果 | 数据预处理 / 问题分析 |
| 三维曲面图 | 双参数响应，直观看局部/全局最优位置 | 模型求解 |
| 迭代收敛曲线 | GA/SA/PSO 等启发式求最优 | 算法小节（**必备**） |
| 帕累托前沿 | 多目标；双目标二维、三目标三维 | 模型求解 |
| 残差分布图 | 回归/拟合优度检验（残差 vs 拟合值、QQ 图） | 模型检验 |
| 等值线/等高线 | 灵敏度分析、二维参数寻优 | 检验 / 求解 |
| 雷达图 | 评价类多方案多指标综合打分 | 模型求解 |
| 云图 | 热力图进阶，连续参数扰动下的响应分布 | 灵敏度分析 |
| 决策树 | 分层建模、方案选择逻辑可视化 | 模型建立 |
| 堆叠面积图 | 多成分占比随参数变化 | 模型求解 |
| 技术流程图（TikZ） | 建模技术路线、算法迭代流程 | 每章开头 / 算法小节 |

选题规则：**一图说一件事**。图上放两个以上不相关结论 → 拆图。

## 二、审美硬标准（不合格就是 low）

1. 分辨率 ≥300 dpi，导出 PNG（论文）+ PDF/SVG（矢量备用）。
2. 配色：一套主色（同一色系深浅）+ 灰阶辅助，最多 5 色；不用 matplotlib 默认 `tab10` 的艳色堆叠。
3. 去噪：删掉上/右边框、网格线改浅灰虚线或直接删、刻度朝内。
4. 中文用 `SimHei`/`Microsoft YaHei`，负号正常显示：`plt.rcParams['axes.unicode_minus']=False`。
5. **坐标轴必带单位**（温度 °C、时间 min、转化率 %）。
6. 图注自解释：不看正文也知道这图画的是什么、条件是什么。
7. 正文必须有解读句："由图 4-3 可见，随温度升高转化率先升后降，峰值出现在 450 °C 附近。"——只贴图不解读等于没画。
8. 三维图视角固定并标注（`view_init(elev=30, azim=45)`），不同版本对比时视角必须一致。

## 三、可复用绘图骨架

```python
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np

plt.rcParams.update({
    "font.sans-serif": ["Microsoft YaHei", "SimHei"],
    "axes.unicode_minus": False,
    "figure.dpi": 300,
    "savefig.dpi": 300,
    "axes.spines.top": False,
    "axes.spines.right": False,
    "axes.grid": True,
    "grid.color": "#DDDDDD",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "font.size": 10.5,
})

MAIN, ACCENT, GRAY = "#2F5597", "#C00000", "#7F7F7F"

def save(fig, path):
    fig.tight_layout()
    fig.savefig(path, dpi=300, bbox_inches="tight", facecolor="white")
    plt.close(fig)
    return path
```

## 四、按图型的实现要点

- **收敛曲线**：横轴迭代次数、纵轴当前最优目标值，画"当前最优"和"本代最优"两条，末端标注收敛代数散点。
- **热力图**：`imshow` + `colorbar(label=单位)`，`cmap="YlGnBu"` 或 `"RdBu_r"`（有正负时用发散色），方格内标数值时字号 ≤8。
- **三维曲面**：`plot_surface` + `cmap="viridis"`，叠加最优点的红球标记 + 投影等高线 `contour`（zdir='z'）。
- **帕累托前沿**：散点 + 前沿连线，被支配点用灰点作背景，标注拐点（膝点）。
- **残差图**：双联子图（残差 vs 拟合值 / 残差 QQ），加 `axhline(0)` 和 ±2σ 参考线。
- **雷达图**：闭合多边形，多方案不同颜色 + 半透明填充（alpha=0.2），指标轴统一归一化到 [0,1] 并注明方向（越大越好/越小越好）。
- **决策树**：`sklearn.tree.plot_tree`，`max_depth≤3`，`filled=True`，类别名用中文。
- **堆叠面积图**：`stackplot`，图例放右侧外置，总量曲线另用折线叠加。

## 五、图片交付

```
figures/qn_<图型>_<变量>.png     # 例：figures/q1_convergence_ga.png
figures/scripts/make_q1_figs.py  # 生成脚本，必须留档可复现
```
论文手只许引用 `figures/` 里已有的文件。**没图就停下报缺口，不许按指标现画一张。**
