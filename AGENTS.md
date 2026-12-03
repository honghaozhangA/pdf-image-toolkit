# AGENTS.md — pdf-image-toolkit

> 由 `~/.workbuddy/templates/AGENTS.md` 复制生成。
> 生成日期：2026-11-28
> 填写说明：带 `<待确认：...>` 的字段，能推断就自己填；推断不出来的**一次性列成清单问用户**，不要一个个问。用户回答后写入，再开始真正的任务。
> 全局规则见 `~/.workbuddy/user-a35faeff-b7b7-41db-9252-f73f53b2ca8f-personal/SOUL.md` 的「全局工作规则」一节，本文件只写本项目特有内容，不重复全局规则。

## 项目概览

- 项目名：pdf-image-toolkit
- 生成日期：2026-11-28
- 技术栈：Python 3.11 + tkinter + PyMuPDF；PyInstaller 打包，默认交付文件夹版（启动快），另留单文件备份
- 这个项目要解决什么：把 PDF 每页导出为一张图片，保留公章，可选去文字水印
- 主要用户 / 使用场景：本机日常手动转换，不需要部署服务器、不联网上传文件

## 启动与验证

- 安装依赖：无需安装；开发用 PyMuPDF 在 `vendor/`，打包用精简版在 `vendor_runtime/`。打包工具用 `build_exe.bat` 按需安装 PyInstaller
- 本地运行：双击 `dist/pdf2img_fast/pdf2img_fast.exe`（推荐），或运行 `run.bat`
- 测试：`py -3.11 selftest.py`；打包后 `dist\pdf2img_fast\pdf2img_fast.exe --selftest`
- 构建 / 发布：双击 `build_exe.bat`，产物 `dist/pdf2img_fast/` 与 `dist/pdf2img.exe`

## 编码约定

- 目录结构与命名风格：单文件模块放根目录（`pdf2img_core.py` / `pdf2img_gui.py` / `selftest.py`），第三方依赖放 `vendor/`，打包产物放 `dist/`
- 禁止改动的文件 / 目录：`vendor/` 里的 PyMuPDF 解压文件（除非升级版本）；`dist/pdf2img.exe` 由打包脚本生成
- 提交规范：暂无 Git 仓库；如初始化，使用常规中文简述 + 英文类型前缀

## 安全边界

- 凭据只记位置不记值；禁止把密钥、Token 写进本文件或 MEMORY.md
- 高风险动作（批量删除、强制推送、改数据库 schema、发外部消息、对外发布）先说明再执行
- 不上传用户 PDF 到任何外部服务；去水印只删命中的文字层，不碰图片/矢量公章

## 协作规则

- 默认中文；代码、命令、变量名用英文
- 结论先行，再给理由
- 技术决策说清「为什么」和「对用户的影响」
