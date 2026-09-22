# 核心 API 速查

这些接口是结构编辑能力，不代表任意生成文件已通过视觉或播放验证。参数以 `scripts/pptx_effects.py` 的签名和 `examples/build_demo.py` 为准。页参数通常是 slide 部件编号；先用 `page_map()` 对应显示页码，不能直接把显示页码当作部件编号。

## 八、生成能力速查

| 方法 | 作用 | 状态 |
|---|---|---|
| `Pptx.blank()` | 用随包底稿新建 deck | 已实现，按目标文件验证 |
| `duplicate_slide(idx)` | 复制幻灯片（保留对象身份） | 已实现，按目标文件验证 |
| `inch(...)` / `pt(v)` | **把英寸/pt 转成 EMU**——所有坐标必须经它 | 已实现，按目标文件验证 |
| `add_shape / add_textbox / add_line` | 造图形/文字/直线（含 `adj` 控圆角半径） | 已实现，按目标文件验证 |
| `add_picture(...)` | **插图**（纯标准库读图片尺寸、自动补 Content_Types 与 rels） | 已实现，按目标文件验证 |
| `add_rect_picture(...)` | **裁切填充插图**（不拉伸原图，避免变形） | 已实现，按目标文件验证 |
| `replace_media(idx, name, data)` | **就地换图**（REWORK：不动形状身份，morph 配对不破；校验格式/比例） | 已实现，按目标文件验证 |
| `merge_fragment(...)` | **合并形状片段**（组件库复用入口；自动处理 id 偏移/换色/改字号/媒体搬迁） | 已实现，按目标文件验证 |
| `set_text / set_position / set_rotation / delete_shape / hide_shape / z_to_top` | 改形状 | 已实现，按目标文件验证 |
| `set_morph / set_transition` | 平滑切换 / 普通切换 | 已实现，按目标文件验证 |
| `pseudo_rotation(...)` | 一键伪旋转（圆环连续转动，零时间轴） | 已实现，按目标文件验证 |
| `fly_in(...)` | 一键飞行构图（从画布外滑入） | 已实现，按目标文件验证 |
| `set_timing(...)` | 写动画时序（**一个 onClick = 一步**） | 已实现，按目标文件验证 |
| `native_motion.apply_motion(deck, slide, effects)` | 原生直线/曲线路径、可控旋转、缩放、有限重复与反向 | 已实现；现有时间轴默认拒绝覆盖，见 18 |
| `add_trigger(...)` | 点击 A 触发 B 的动画 | 已实现，按目标文件验证 |
| `set_video / set_audio` | 媒体播放条件 | 实验性，需播放验证 |
| `set_3d(...)` | 3D 透视、挤出、倒角 | 已实现，按目标文件验证（简单场景）★★★★☆ |
| `set_custgeom(...)` | 手绘矢量路径 | 已实现，按目标文件验证 |
| `set_notes(...)` | 演讲者备注（自动补 rels 与 Content_Types） | 已实现，按目标文件验证 |
| `parse_timing(idx)` / `resync_timing(idx)` | 读回动效 / 删形状后清理动效 | 已实现，按目标文件验证 |
| `verify()` | **静态自检，输出问题列表**——每次 save 后都该跑 | 已实现，按目标文件验证 |
| 复杂 3D（旋转台、灯光动画） | —— | **MANUAL** |
| SmartArt 生成与重排 | —— | **MANUAL** |
| 原生图表（`ppt/charts`） | 核心库未提供生成接口；保留现有原生图表，可交给支持原生图表的工具处理 | **PLANNED** |
| 视频编码转码 | —— | **MANUAL** |

> **坐标单位警告**：库里所有坐标/尺寸一律是 **EMU**（1 in = 914400，1 pt = 12700）。
> 直接传英寸数字（如 `1.25`）会让形状塌成不可见的点，而且**不报错**。
> 一律用 `inch(x, y, w, h)` 或 `pt(n)` 包一层。

---

