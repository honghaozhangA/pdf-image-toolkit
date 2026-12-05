# AGENTS.md — pdf-image-toolkit

> 由 `~/.workbuddy/templates/AGENTS.md` 复制生成。
> 生成日期：2026-11-28（2026-12-05 按扩展规格更新）
> 全局规则见 `~/.workbuddy/user-a35faeff-b7b7-41db-9252-f73f53b2ca8f-personal/SOUL.md` 的「全局工作规则」一节，本文件只写本项目特有内容，不重复全局规则。

## 项目概览

- 项目名：pdf-image-toolkit
- 技术栈：Python 3.11 + tkinter + PyMuPDF + python-docx + Pillow；PyInstaller 打包，默认交付文件夹版（启动快），另留单文件备份
- 这个项目要解决什么：本机日常 PDF 处理四件事 —— 每页导出图片（保留公章、可去文字水印）、转 Word（版式锁定）、叠加签名盖章（原内容零改动）、原位改字（只删文字层）
- 主要用户 / 使用场景：本机日常手动处理，不部署服务器、不联网上传文件

## 扩展规格

- `PDF-EXTENSION-SPEC.md`：PDF→Word + PDF 编辑的完整设计、验收标准与任务拆分。**改这两个模块前必读**，尤其 §2 决策、§5.3 framePr 要点、§6.7 安全机制。
- 已实现范围：规格的 M1–M5（坐标层、文本落位、非文本元素、叠加编辑、界面）。M6 保真度评测为人工抽检替代。

## 启动与验证

- 安装依赖：`py -3.11 -m pip install -r requirements.txt`（pymupdf / python-docx / pillow）
- 本地运行：`run.bat`（优先用 `../.tools/python`），或 `py -3.11 pdf2img_gui.py`
- 测试：`py -3.11 selftest.py`；打包后 `dist\pdf2img_fast\pdf2img_fast.exe --selftest`
- 构建 / 发布：`build_exe.bat` →（`package.py` 打 zip）→ `build_installer.bat` 生成安装程序 `dist/PDF工具箱_安装程序_v*.exe`
- 安装程序自测：`dist\PDF工具箱_安装程序_v2.0.0.exe /S /DIR=<临时目录> /NORUN` → 检查文件/快捷方式/注册表 → 运行 `<临时目录>\uninstall.exe /S` → 确认目录与注册表已清理
- 可选依赖：`rapidocr-onnxruntime`（OCR）、`windnd`（拖放）、`opencc`（繁转简）。缺失时功能降级并提示，不报错退出。

## 模块边界（重要）

| 模块 | 职责 | 约束 |
|---|---|---|
| `pdf2img_core.py` | 转图片 + 去文字水印 | 既有行为不可改坏，回归必须保持 SELFTEST OK |
| `pdf_convert_core.py` | PDF → DOCX | 不 import tkinter；单页失败不中断整份 |
| `docx_layout.py` | 坐标换算唯一入口 + framePr/锚定图/浮动表格 | **所有 pt→twip/EMU 换算只能走这里**；XML 子元素顺序必须符合 OOXML schema |
| `font_map.py` | 字体名清洗与映射 + 按目标字体量字宽 | 必须剥掉 `ABCDEE+` 前缀；`measure_text` 量不出时返回 None，调用方要能退回保守值 |
| `safe_io.py` | `os.replace` 重试落地 | 只用于「临时文件 → 目标」这一处，不承担其它职责 |
| `pdf_edit_core.py` | 叠加式编辑 + 页面操作 | 只新增 XObject，禁止擦除；必须保留四项校验 |
| `pdf_text_edit.py` | 原位改字 | 两阶段擦写；`apply_redactions` 必须 images/graphics=NONE |
| `pdf_probe.py` | 扫描件诊断 | 无 OCR 依赖 |
| `pdf_ocr.py` | 可选 OCR | 引擎缺失只报错不崩 |
| `pdf2img_gui.py` | 界面四 Tab | 只调 core；并发用 threading+queue+after，不用 asyncio |

## 编码约定

- 目录结构：单文件模块平铺根目录；运行时依赖走 `../.tools/python`（便携 Python，含 pymupdf/python-docx/pillow/pyinstaller），不再维护 `vendor/` 目录；打包产物放 `dist/`；安装程序相关代码集中在 `installer/`
- 安装程序：**不用 Inno Setup / NSIS**（本机无、外网下载受限），全部由 `installer/installer.py` 自己实现；装到 `%LOCALAPPDATA%\Programs` 免提权；快捷方式靠 PowerShell 的 WScript.Shell（不引 pywin32）；卸载信息写 `HKCU\...\Uninstall\PDFToolbox`
- 坐标换算：`docx_layout.to_twip / to_emu / convert`，禁止各模块自行乘 20 或 12700
- 页面定位：文本用 `w:framePr`（page 锚点，页边距必须 0）；图片用 `wp:anchor`；表格用 `w:tblpPr`
- 批处理文件（`.bat`）**只写 ASCII**：cmd 按 GBK 解析 UTF-8 中文会把命令行拆断；含中文的路径/文件名一律交给 Python 脚本处理（见 `installer/finalize.py`）
- 框宽与折行：`add_frame_text` 的宽度必须 ≥「PDF span 宽」与 `measure_text()` 量的目标字体自然宽度的较大值；每个段落都要 `_disable_auto_space()`（关 `autoSpaceDE/DN`），否则中英混排会被 Word 自动间距顶到下一行。**这两条是"转完换行了"的根因，别删。**
- 禁止改动：`dist/` 里的产物由脚本生成；`build/`、`*.spec`、`installer/_stage/`、`installer/app.ico` 是中间物，不要提交
- 提交规范：常规中文简述 + 英文类型前缀（`feat:` / `fix:` / `docs:`）

## 安全边界

- 凭据只记位置不记值；禁止把密钥、Token 写进本文件或 MEMORY.md
- 高风险动作（批量删除、强制推送、改数据库 schema、发外部消息、对外发布）先说明再执行
- **不上传用户 PDF 到任何外部服务**
- 编辑类操作必须遵守：原文件只读 → 生成 `.bak` → 写临时文件 → 四项校验通过才 `os.replace` → 失败恢复且不留半截文件
- 去水印/改字只删命中的文字层，绝不触碰图片与矢量公章（`graphics=PDF_REDACT_LINE_ART_NONE`）

## 已知取舍（不要"顺手修掉"）

- 转 Word 是**版式锁定**：改字不自动重排，这是设计取舍，不是缺陷
- 印章区整体光栅化后，章内文字不可选中（否则会重影）
- 旋转文字在转换时降级为图片、在改字时跳过
- 合并单元格混乱的表格退回文本落位（版式正确 > 结构语义）

## 协作规则

- 默认中文；代码、命令、变量名用英文
- 结论先行，再给理由
- 技术决策说清「为什么」和「对用户的影响」
- 改完核心模块必须跑 `selftest.py`，并优先用本机 Word（COM 转 PDF）验证 docx 不弹「修复」
