# 第二批模板对应关系（本包不含模板文件）

第二批走**母版模式**：直接用设计者做的母版，只往占位符里填字，版式一行不动。
模板放在 `<dataRoot>/00-template/FudanPPT第二批母版修正版/` 下；仓库里同路径位于
`FudanPPT_ForDSH_templates/FudanPPT第二批母版修正版/`，插件用 `templates.json` 的 `raw` 按需下载单套。

| id | 名称 | 模板文件 | 画布 | 状态 |
|---|---|---|---|---|
| b2-1 | 第二批-棕色学术 | `FudanPPT第二批母版修正版/1 棕色学术风简约答辩模板.pptx` | 20×11.25 | **held**（版面被改坏，暂不发布） |
| b2-2 | 第二批-晚霞江湾 | `FudanPPT第二批母版修正版/1_复旦大学江湾校区梦幻晚霞主题模板.pptx` | 10×5.625 | ready |
| b2-3 | 第二批-深蓝课堂 | `FudanPPT第二批母版修正版/2 深蓝色简约课堂汇报模板.pptx` | 20×11.25 | ready |
| b2-4 | 第二批-红色党建 | `FudanPPT第二批母版修正版/2_复旦大学江湾校区红色党建主题模板.pptx` | 20×11.25 | ready |
| b2-5 | 第二批-红色学术 | `FudanPPT第二批母版修正版/4 红色学术风简约答辩模板1.pptx` | 20×11.25 | ready |
| b2-6 | 第二批-蓝色简约 | `FudanPPT第二批母版修正版/4_复旦大学江湾校区蓝色简约主题模板.pptx` | 13.333×7.5 | ready |

## 每套的配置

`engine/master_cfg/<模板文件名>.json`，字段含义：

- `layouts`：cover / toc / sect / body / ending 各用第几个版式（**按索引**，不看名字）
- `title_pt / sect_pt / toc_pt / body_pt`：各角色字号（画布不是 13.333in 时按比例折算）
- `cover`：标题占位符 idx、颜色、副标题、附注文字
- `toc`：条目起点 `x,y`、行距 `step`、宽度 `w`
- `sect`：标题 idx、序号是否并入标题（`number_in_title`）、颜色、竖直微调 `title_dy`
- `body`：标题/正文占位符 idx、正文宽度、正文底边 `text_bottom`、图的 `fig_x/fig_y/fig_w`；
  版式没有标题框时用 `"mode": "custom"`，按比例自建标题/首句/正文三块
- `ending`：致谢文字与字号，`"text": false` 表示不写字
- `plan`：页面顺序，如 `cover,toc,sect,body,body,...`

## 画布与字号换算

三套是 20in 宽（红1、深蓝、党建），两套是 13.333in（蓝简约），一套 10in（晚霞）。
大画布上的 pt 值看起来偏大是正常的：20in 页面上 42pt ≈ 13.333in 页面上的 28pt。
配置里写的是**实际 pt**，校验器会按画布折算回设计档位再判断。
