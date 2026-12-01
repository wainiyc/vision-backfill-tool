# 视力数据回填工具（Vision Backfill Tool）

把「视力检查数据表」中的 8 项视力数据，按学生身份自动回填到「信息表（台账）」，并输出一份异常清单供人工核对。

面向学校体检 / 视力筛查场景的 Windows 桌面工具，**完全离线运行，数据不出本机**。

> 当前版本 **v5.0.2**　·　Python 3.13 + PyQt6　·　单文件源码约 2800 行

---

## 解决什么问题

学校做完视力筛查后有两份 Excel：**数据表**（检查结果，含 8 项视力）和**信息表**（学生台账，视力列是空的）。
人工逐条对照填 1897 个学生既慢又容易错行——把 A 的视力填给 B 是数据事故。

本工具负责：读入两份表 → 按学生身份匹配 → 写入 8 项视力 → 把没写进去的逐条说明原因。

## 主要功能

- **三要素匹配**：姓名拼音 + 性别 + 出生日期，归一化后完全一致才匹配
- **学籍号优先（可选）**：开启后先校验学籍号，不一致只记异常、仍按三要素继续匹配
- **视力完整性校验**：8 项视力缺任意一项即不写入，记入异常表并在信息表备注标注
- **模板兼容**：表头行自动识别，支持「裸眼视力 → 右眼/左眼」两级表头自动拼接
- **批量处理**：数据表可选「全部工作表」，一次处理按年级拆分的多个 sheet
- **格式与样式保留**：支持 `.xls` / `.xlsx`，以原信息表为底稿写出，保留列宽/字体/边框/数字格式
- **异常三张表**：异常信息记录 / 信息表中未找到 / 学籍号问题，按三要素分组并标注来源工作表

## 快速开始

**直接运行（推荐）**

双击 `dist/视力数据回填工具.exe`（Windows 10 / 11，无需安装 Python 或 Office）。

**从源码运行**

```bash
pip install -r requirements.txt
python src/vision_backfill.py
```

**回归自检 / 打包**

```bash
python tests/test_selftest.py    # 15 个场景，看到 SELFTEST OK 即通过
python tools/build.py            # 打包 → dist/视力数据回填工具.exe
```

## 目录结构

```
vision-backfill-tool/
├── src/vision_backfill.py      # 全部代码（核心逻辑 + GUI + 自检）
├── docs/                       # 文档
│   ├── 使用说明.md              #   使用者手册（老师看）
│   ├── 开发文档.md              #   架构 / 规则 / 踩坑（开发看）
│   ├── AI_HANDOFF.md           #   AI 交接文档（接手者先读这个）
│   ├── 版本总览.md              #   版本索引与迭代沿革
│   └── pdf/                    #   上述文档的 PDF 版
├── assets/                     # 图标、界面截图、示例数据
├── tools/                      # 打包、归档、图标与 PDF 生成脚本
├── tests/test_selftest.py      # 测试入口
├── releases/                   # 历次版本快照（源码 + 文档，不含 exe）
├── dist/视力数据回填工具.exe    # 当前版本可执行文件
├── vision_backfill.spec        # PyInstaller 配置
└── requirements.txt
```

## 文档怎么选

| 你的角色 | 先读 |
| --- | --- |
| 第一次使用软件 | [docs/使用说明.md](docs/使用说明.md) |
| 要改代码 / 加功能 | [docs/AI_HANDOFF.md](docs/AI_HANDOFF.md) → [docs/开发文档.md](docs/开发文档.md) |
| 另一个 AI 接手项目 | [docs/AI_HANDOFF.md](docs/AI_HANDOFF.md)（专为此写的） |
| 想知道每版改了什么 | [docs/版本总览.md](docs/版本总览.md) / [CHANGELOG.md](CHANGELOG.md) |

## 发版流程

```bash
# 1. 改代码并更新 APP_VERSION
python tests/test_selftest.py                    # 2. 自检
python tools/生成PDF说明.py                        # 3. 重新生成 PDF（如改了文档）
python tools/生成开发文档PDF.py
python tools/build.py                            # 4. 打包
python tools/归档新版本.py v5.0.3 "改了什么"        # 5. 归档快照 + 校验值
git add -A && git commit -m "release: v5.0.3" && git push
```

## 说明

- 匹配口径、异常分类均按学校实际台账定制，改规则前请读《AI 交接文档》第 6 章的「禁忌」清单
- 本仓库为私有仓库，未附带开源许可证
