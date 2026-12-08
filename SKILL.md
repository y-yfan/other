---
name: visio-flowchart
description: "将自然语言描述转换为专业 Visio 流程图。以 Mermaid 作为中间表示做结构自检，内置脚本解析为绘图 spec，Graphviz 自动布局，通过 COM 控制本机 Visio 出图并导出 VSDX + PNG 预览。当用户提到流程图、画流程图、visio、flowchart、业务流程、审批流、登录流程、订单流程、数据流、状态机、决策树、接口关系图、接口图、架构示意图，或任何“把 X 画成流程图/示意图/架构图”的请求时使用，即使未明确提到 Visio 也应触发。"
version: 4.2.0
agent_created: true
---

# Visio 流程图绘制 Skill

把自然语言描述转换为专业的 Visio 流程图，输出 VSDX 文件 + PNG 预览。

## 核心思路

**Mermaid 作为校验用中间表示**——模型先生成 Mermaid 文本自检结构（孤立节点？分支完整？方向正确？），确认无误后由内置脚本解析成绘图 spec，Graphviz 自动排版，COM 驱动 Visio 出图。模型不必手算坐标。

## 前置依赖（本机 Windows）

- 已安装 **Microsoft Visio**（COM 已注册）。
- Python 包 **pywin32**：`pip install pywin32`。
- 自动布局优先使用本 skill `scripts/graphviz/dot.exe`；若该目录为空，引擎**首次运行时会自动从原插件路径探测并复制**（`visio-drawing-plugin/skills/visio-flowchart/scripts/graphviz/`），之后自给自足。如果原插件路径也不存在，则回退到内置纯 Python 布局（仍可用，排版略逊）。

> 本 skill 的脚本都位于其 `scripts/` 目录。调用时传入该目录的**绝对路径**（即安装本 skill 的目录下的 `scripts`）。例如用户级安装路径为 `~/.workbuddy/skills/visio-flowchart/scripts/`。

## 流程概览

```
用户意图 → [1]理解意图 → [2]抽取节点与边 → [3]生成Mermaid+自检
    → [4]脚本解析成spec → [5]COM绘制+导出 → [6]增量改图（按需）
```

---

## 阶段 1 — 理解意图

从用户描述中提取：
- 流程主题和边界（起点、终点）
- 关键判断分支（是/否、成功/失败）
- 并行路径、循环、异常处理
- 用户对方向、模板、页面大小的偏好（如有）

**合理默认**（不需要追问的）：

| 参数 | 默认值 |
|---|---|
| 方向 | top-to-bottom |
| 连接器样式 | orthogonal |
| 模板 | basic_flowchart |
| 页面大小 | A4（节点多时自动升 A3） |
| 自动布局 | true |

**只有当意图模糊到无法推断**时才追问（例如完全没说流程内容）。否则直接画完给预览，让用户看图说话——这比来回问答高效。

---

## 阶段 2 — 抽取节点与边

把用户意图结构化：

- **节点类型映射**（读 `references/shape_palette.md` 查完整表）：
  - 开始/结束 → `Start`（Mermaid: `id([文本])`）
  - 处理步骤 → `Process`（Mermaid: `id[文本]`）
  - 判断/条件 → `Decision`（Mermaid: `id{文本}`）
  - 数据输入/输出 → `Data`（Mermaid: `id[/文本/]`）
- **边**：标注分支标签（"是/否"、"成功/失败"等）
- 为每个节点分配**短稳定 id**（如 `n1, n2, ...`），Mermaid 和 spec 共用

---

## 阶段 3 — 生成 Mermaid 并自检

### 3a. 生成 Mermaid

产出标准 Mermaid flowchart 文本，格式：

```mermaid
flowchart TD
    n1([开始])
    n2[输入用户名]
    n3{用户存在?}
    n4[返回错误]
    n1 --> n2
    n2 --> n3
    n3 -- 是 --> n5
    n3 -- 否 --> n4
```

节点形状语法（参见 `references/shape_palette.md`）：
- `id([text])` = Start/End（stadium）
- `id[text]` = Process（矩形）
- `id{text}` = Decision（菱形）
- `id[/text/]` = Data（平行四边形）

方向关键字：`TD`/`TB`=从上到下，`LR`=从左到右，`BT`=从下到上，`RL`=从右到左。

### 3b. 自检清单

在进入下一步之前，逐项检查。每条规则都有"为什么"——避免引擎画出结构错乱的图：

1. **每个非终止节点至少有 1 条出边**。为什么：无出边的中间步骤是死胡同，流程不完整。
2. **判断节点必须有 2 条出边且标签互补**（如"是/否"）。为什么：单分支判断等于没判断，遗漏路径。
3. **无孤立节点**（除非用户明确要）。为什么：孤立节点不会被连接，图残缺。
4. **起止节点唯一或语义合理**。为什么：多个起止点会导致阅读混乱。
5. **方向与用户描述一致**。为什么：top-to-bottom 画成 left-to-right 视觉混乱。

**自检不通过则修正 Mermaid 后再继续，不要带病进入下一步。**

---

## 阶段 4 — Mermaid → spec（调用脚本）

把自检通过的 Mermaid 写入 `.mmd` 文件，然后调用解析脚本：

```bash
python <skill-scripts>/mermaid_to_spec.py <input.mmd> \
    --output <spec.json> \
    --page-name "用户登录流程图" \
    --page-size A3 \
    --direction top-to-bottom \
    --connector-style orthogonal
```

脚本纯 Python（无 node 依赖），把 Mermaid 解析成引擎 spec JSON。节点坐标留占位（auto_layout 兜底）。

**如果解析失败**：脚本会报出哪行 Mermaid 有问题，根据报错修正后重跑。

---

## 阶段 5 — COM 绘制 + 导出

### 5a. 前置检查

```bash
python -c "import win32com; import pythoncom" 2>&1 && echo OK || echo "需要: pip install pywin32"
```

pywin32 未装则提示用户安装，不继续。

### 5b. 一条龙绘制

```bash
python <skill-scripts>/draw_flowchart.py <input.mmd> \
    --output-dir <output-dir> \
    --page-name "流程图" --page-size A4
```

这条命令内部完成：Mermaid 解析 → spec 构建 → COM 绘制 �� Graphviz 自动布局 → 导出 VSDX + PNG。

> **中间文件清理**：`.mmd` 和 `spec.json` 是临时中间产物，绘制成功后应自动删除。最终交付物只有两个文件：`vsdx/*.vsdx` 和 `preview/*.png`。不要在 workspace 留下中间产物。

### 5c. 输出位置

```
<output-dir>/
  vsdx/<task_id>.vsdx    ← Visio 文件
  preview/<task_id>.png  ← 预览图
```

把 PNG 路径回显给用户查看。如果 auto_layout=true（默认），Graphviz dot 自动排版——模型不必手算坐标。

> **坐标系注意事项**：Graphviz 和 Visio 的 Y 轴方向相同（都是从下往上增长，Y 值越大位置越靠上）。在将 Graphviz 坐标转换为 Visio PinY 时，**不需要翻转 Y 轴**，只需进行平移即可。错误的翻转会导致流程图上下颠倒。

### 5d. 也可分步执行

如果需要调试或手动调整 spec：

```bash
# Step 1: Mermaid → spec
python <skill-scripts>/mermaid_to_spec.py input.mmd --output spec.json

# Step 2: spec → Visio（可手动编辑 spec.json 后再跑）
python <skill-scripts>/visio_draw.py --input spec.json --output-dir ./output
```

### 5e. 禁用自动布局

如果 Graphviz 布局效果不理想，可以禁用自动布局，让节点按 spec 里的坐标排列：

```bash
python <skill-scripts>/draw_flowchart.py input.mmd --no-auto-layout
```

此时需要在 spec 里手动指定每个节点的 `x`/`y` 坐标。

---

## 阶段 6 — 增量改图（按需）

用户说"把判断框改成绿色""删掉某步""重新排成左右"时：

1. **修改 spec**：根据用户意图修改 spec.json（改 fill_color、删 shape、改 layout_direction 等）
2. **重画**：重新调 `visio_draw.py --input modified_spec.json`

注意：当前 CLI 一次性模式下每次绘制会启动/关闭 Visio 进程。对于小改动（改颜色、加节点），最稳的路径是**修改 spec 后重画**，而不是尝试复用 task 状态。

---

## 特殊风格 — 方框 + 空心粗箭头接口关系图（一步出图）

「接口关系图」常见样图风格是：**方框 + 空心粗箭头 + 箭头上方两行接口标签 + 容器名加粗**。引擎原生只有细线箭头，没有空心块箭头/无边框文字——**不要再手写 COM 后处理脚本**，用封装管线一步出图：

### 用法

写一份高层 spec（完整样例见 `assets/interface_sample.json`）：

```json
{
  "page_name": "XX接口图",
  "container": {"text": "智环系统", "x": 6.6, "y": 4.4, "w": 4.6, "h": 6.4},
  "boxes": [
    {"text": "外部系统A", "x": 1.6, "y": 6.2, "w": 2.4, "h": 1.0, "font_size": 10},
    {"text": "XX导入单元", "x": 6.6, "y": 6.2, "w": 2.4, "h": 1.0}
  ],
  "block_arrows": [
    {"from": "外部系统A", "to": "container", "label": "JK-01\n数据流入", "direction": "right"},
    {"from": "模块A", "to": "模块B", "direction": "both"}
  ]
}
```

要点：
- `container`：无文字背景框 + 容器名（画在其左下角加粗）。背景框由脚本自动置于 `shapes` 首位沉底
- `boxes[].x/y` 为**中心点**（英寸，Y 越大越靠上）；`bold: true` 可加粗框文字（引擎 spec 无 bold）
- `block_arrows[]`：
  - 端点写 `"container"` → 箭头起止于**容器边缘**（样图惯例：外部源 → 容器边缘，容器内单元只做行标签与箭头对齐）
  - `direction`: `right`（尖指向 to，默认）/ `left` / `both`（双向两端箭头尖）
  - 箭头 y 取**非 container 端**的 y，保证与目标行对齐；标签默认在箭头上方，`"side": "below"` 可改下方

一条命令出图：

```bash
python <skill-scripts>/draw_interface_diagram.py -i spec.json -o <绝对输出目录>
```

产出 `out/vsdx/*.vsdx`（可编辑）+ `out/preview/*.png`（含箭头最终版；引擎的纯方框 PNG 会被覆盖，不留中间产物）。

### 三个踩坑（管线已内置规避，知悉即可）

1. **空心粗箭头引擎不支持** → `block_arrows.py` 用 `DrawPolyline` 自绘多边形（白填充/黑描边/0.75pt）。
2. **页面自动缩放坐标漂移** → 引擎 `run()` 结束会 `Page resized to X x Y to fit content`，spec 坐标 ≠ 最终 VSDX 坐标。箭头端点**一律按形状文字反查实际 PinX/PinY** 定位，绝不依赖 spec 坐标。若手写后处理，也必须这样做。
3. **无边框文字引擎不支持** → 标签/容器名用 `FillPattern=0` + `LinePattern=0` 矩形模拟。

只补箭头、不重画时，可对已有 VSDX 单独跑后处理：

```bash
python <skill-scripts>/block_arrows.py <vsdx> --arrows arrows.json [--png out.png] [--container 智环系统]
```

## Troubleshooting

| 问题 | 解决 |
|---|---|
| `pywin32 not installed` | `pip install pywin32` |
| `Visio COM not registered` | 确认本机安装了 Microsoft Visio |
| Mermaid 解析失败 | 检查节点形状语法是否正确（`([text])` 不是 `((text))`） |
| 图形位置错乱 | 确保 `auto_layout: true`，让 Graphviz 排版 |
| 连接线从中心出发 | 连接点查找失败的回退行为；尝试 `connector_style: orthogonal` |
| 中文乱码 | 确保 .mmd 文件 UTF-8 编码；脚本内部用 UTF-8 读写 |
| **流程图上下颠倒** | 检查 `_layout_graphviz` 中的 Y 坐标转换逻辑。Graphviz 和 Visio 的 Y 轴方向相同（都是从下往上），**不需要翻转 Y 轴**。如果看到"开始"在底部、"结束"在顶部，说明 Y 轴被错误翻转了。 |
| 导出失败 `Visio 无法写入此目录或磁盘驱动器` | **输出目录必须用绝对路径**。`--output-dir ./out` 会失败；用 `C:/abs/path/out` |
| 节点文本溢出框 / 文字挤在一行 | mermaid_to_spec 固定 1.0×0.5 in 小框不适合多行内容。**信息密集的流程图直接手写 `spec.json` + `--no-auto-layout`**，给每个 shape 设合理的 `width/height` |
| 多行文本怎么写 | `spec.shapes[].text` 中直接含 `\n`（chr10）即可，赋给 Visio `shape.Text` 自动换行；mermaid 路径不支持 |
| Visio 坐标方向 | PinY **Y 越大越靠上**（不是越靠下）。手排坐标时开始节点 Y 大、结束节点 Y 小才能保证阅读顺序自上而下 |
| 退回/旁路连线穿透主流程框 | 主流程同 X 时，回退线需走主流程外侧（如 X≤2.5）。常用技巧：加一个"中间路由"Process 节点放在主流程对侧，再连回目标节点 |
| **用边框把一组节点"框起来"（分组容器）** | 用 `shape_type:"rectangle"` + `fill_color`/`line_color` 画一个大背景矩形。关键：**背景框必须放在 `spec.shapes` 列表最前面**，引擎按列表顺序绘制，先绘制的沉到底层，后绘制的节点才不会被子遮挡。分组框不要写进 `connectors`（只作视觉容器）。多阶段分组各用不同浅色填充区分 |
| **流程图线条发黑/太粗** | 引擎默认节点框/连线可能偏粗（尤其直线回退 `2pt`、连线 `1pt`）。**统一在 `_apply_style` 中显式设置 `LineWeight`（如 `0.75pt`），并把 `_apply_color`/`_draw_line` 的线宽同步改细**。细线流程图更清爽，也避免密集背景框压迫感 |
| **接口关系图（空心粗箭头风格）** | 不要用 connectors（细线）硬画，走「特殊风格」章节的 `draw_interface_diagram.py` 一步出图 |
| **补画的箭头/元素位置错乱** | 引擎结束时会自动缩放页面（spec 坐标 ≠ VSDX 实际坐标）。后处理必须**按形状文字反查实际 PinX/PinY** 定位（`block_arrows.py` 已内置），不要沿用 spec 坐标 |

## 文件结构

```
visio-flowchart/
├── SKILL.md
├── scripts/
│   ├── mermaid_to_spec.py   # Mermaid → spec 解析器（纯 Python）
│   ├── visio_draw.py        # COM 绘制引擎（shapes/connectors/layout/export）
│   ├── draw_flowchart.py    # 一条龙入口（串联上面两个）
│   ├── block_arrows.py      # 空心粗箭头+无边框文字 后处理器（可独立对已有 VSDX 用）
│   ├── draw_interface_diagram.py # 一步出图：方框+空心粗箭头接口关系图
│   └── graphviz/            # 自带的 Graphviz dot.exe + DLL（自动布局用，可选）
├── references/
│   ├── spec_reference.md    # 引擎 spec 字段全集 + 取值范围
│   └── shape_palette.md     # shape_type/颜色/Mermaid语法 速查
└── assets/
    ├── sample.mmd           # 示例：注册流程 Mermaid，可直接试跑
    └── interface_sample.json # 示例：接口关系图（空心粗箭头）高层 spec
```

## 快速试跑

用内置样例验证管线（阶段 1/3/4 不依赖 Visio，可用于自检安装）：

```bash
python <skill-scripts>/draw_flowchart.py <skill-root>/assets/sample.mmd \
    --output-dir ./visio-output --page-name "注册流程"
```

若本机装好 Visio + pywin32，会直接产出 `visio-output/vsdx/*.vsdx` 与 `visio-output/preview/*.png`。

## 本机固化配置（FAN 工作机，实测有效）

| 项 | 值 |
|---|---|
| Python 解释器 | `D:/Python/Python312/python.exe`（pywin32/olefile 已装） |
| 输出目录 | `C:/Users/hrsz117/Desktop/tb/visio-output/<图名>/`，**必须绝对路径** |
| 批量绘制前 | `taskkill /F /IM VISIO.EXE` 清僵尸进程（COM 一次模式异常退出会残留） |
| 输出目录会累积多次产物 | 取 `ls -t` 排最新的 `task-*.vsdx/.png`，不要凭文件名猜 |
| 投标流程图默认风格 | 黑白无填色（fill `RGB(255,255,255)` / line `RGB(0,0,0)`）、线宽 0.75pt、font_size 12、节点文字一行 |

## 投标/公文流程图硬约束（用户定稿范式，违反会被打回）

1. **方向**：线性流程必须单列自上而下竖向（手排坐标时开始节点 Y 最大、结束节点 Y 最小），绝不用两列蛇形；判断菱形保持竖向主干、"否"分支向左右伸出，且**否/异常分支以终止节点收尾（死胡同合法，范本如此）**，不要强行回连"结束"造成长回绕线。
2. **坐标**：信息密集图直接手写 spec.json + `auto_layout:false`，逐节点给 x/y/width/height（英寸，Y 越大越靠上）；分层间距 1.2~1.4。
3. **验证**：画完必须用图片查看工具打开 PNG 做视觉自检，查询要具体到检查项（菱形是否生效、连线是否穿框、是/否标签是否清晰、箭头有无缺失），不要只看脚本退出码。

## 引擎坑（2026-11 实战固化，必读）

| 坑 | 原因与对策 |
|---|---|
| **`connector_type: "straight"` 连线穿过节点框** | straight 走 `DrawLine` 从形状**中心**到中心（无连接点查找），线后画会压在框上。**一律用 `orthogonal`**（Dynamic Connector + Glue 连接点，自动从框边缘出发）。同 X 竖直主干下 orthogonal 视觉与直线无异 |
| **`shape_type` 大小写敏感** | 必须写 `Start` / `Process` / `Decision` / `End` / `Data`（对应 master 映射表）。小写 `decision` 不映射菱形 master，会**画成矩形**且不报错 |
| **`label`/`label_dx` 只对 straight 生效** | orthogonal 的标签落在线中点（单条线单标签没问题）；多条平行同向线的标签会叠，此时删同位语标签或改 straight 手动 label_dx |
| **引擎结束会自动缩放页面** | spec 坐标 ≠ 最终 VSDX 坐标。任何对已有 VSDX 的后处理必须按形状文字反查实际 PinX/PinY 定位 |
| **PNG 预览是 192dpi 位图** | EMF 是矢量；判断最终清晰度以 EMF 为准，PNG 只查结构 |

## 嵌入 Word 交付（OLE 管线，一步完成）

KWPS/WPS COM 的 `AddOLEObject` **不落盘**（内存态成功、Save 后丢失），必须手工构造。技能自带脚本：

```bash
D:/Python/Python312/python.exe <skill-scripts>/embed_visio_ole.py \
  --docx "C:/.../建设实施方案.docx" \
  --vsdx "C:/.../vsdx/task-xxx.vsdx" \
  --anchor-prefix "支撑维护功能的业务流程围绕" \
  --caption "支撑维护功能业务流程图" \
  --cached-num "5-15" \
  --ref-prefix "支撑维护功能业务流程如" \
  --bookmark "_RefFig5_15" \
  --comment "【会议意见响应】补充业务流程图……"
```

脚本做的事：Visio COM 导出 EMF → 克隆 docx 内既有 `oleObject*.bin` 模板流（\x01CompObj/\x01Ole/ObjInfo）+ Package 流 = vsdx 原始字节，新建 CFB → 添加 EMF/bin part + relate_to → 锚点段后插入"引用段（REF 交叉引用域）+ OLE 空段（w:object, ProgID Visio.Drawing.15）+ 图题注（Caption + STYLEREF 1 \s + SEQ 图 \* ARABIC \s 1 + 书签）"→ 可选批注（author/initials 参数化）。

配套铁律（脚本已内置，手工改 XML 时必须遵守）：

- **显示尺寸**：EMF rclFrame 是内容紧凑 bbox，读 header（偏移 24，0.01mm 单位）取宽高比，**高度固定 620pt 等比定宽**（整页竖图）；不要盲套版心宽。
- **REF 书签跨度**：bookmarkStart 在"图 "文字 run 之前，bookmarkEnd 在最后一个 SEQ end fldChar run 之后、标题文字 run 之前——否则 F9 后 REF 显示整条题注。
- **REF 缓存值**：须为完整"图 X-Y"/"表 X-Y"形态，"如/见"留域前、"所示"留域后；缓存与书签内容不一致时未刷新状态显示错。
- **书签 id 防撞**：新书签 w:id 必须大于 docx 现有最大 id（脚本自动取 max+1）。
- **验证方式**：OLE part 引用要搜 `word/_rels/document.xml.rels` + rId，document.xml 里只有 r:id 不含文件名。
- 前提：docx 内需已有至少一个 Visio OLE bin 作模板（投标文档通常已有；全新文档先用 Visio/WPS 手工插一次再跑脚本）。
