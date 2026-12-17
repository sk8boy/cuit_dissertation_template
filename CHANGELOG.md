# 更新日志

本文件记录成都信息工程大学硕士学位论文模板的所有重要变更。

格式基于 [Keep a Changelog](https://keepachangelog.com/zh-CN/1.1.0/)，版本号遵循 [语义化版本](https://semver.org/lang/zh-CN/)。

> 注：v1.3.x 与 v1.4.x 期间存在多个未单独打标签的构建版本（如 v1.3.7、v1.4.1、v1.4.6 ~ v1.4.18 等），
> 其变更已合并记录在其后最近的标签版本中。

## [2.0.0] - 2026-12-17

### 新增

- 新增“发布盲审版（盲评版）”功能：在 Word 菜单中一键生成去除个人信息的盲审文档
  - 自动清除封面中的姓名、学号、导师等个人信息
  - 重建声明页并替换为盲审内容，空行与虚线格式匹配新版声明页要求
  - 对研究成果与致谢章节进行脱敏简化处理
  - 自动刷新盲审版页码与页眉页脚
  - 支持从 `.dotm`/`.docm`/`.docx` 文件生成独立的 `_盲审.docx`
  - 盲审文件名自动取“学号_论文题目”，并过滤文件名中的非法字符与控制字符（`BlindSafeName`）
  - 生成盲审文档后同步导出同名 PDF，并在完成提示中展示输出路径
  - 兼容盲评版论文模板：新增 `ContentControlExists`、`IsBlindVersion` 等函数，缺失的个人信息控件自动跳过
  - 新增 `CenterTextBoxText` 实现文本框内容垂直居中，调整“关于”对话框排版
- `Build.ps1` 新增 `-Major`/`-Minor`/`-Patch` 语义化版本升级开关（三者互斥），以及 `-SkipEnvCheck` 环境检查跳过开关
- 新增构建环境检查：检测 WPS 主程序进程，并自动启动 Microsoft Word 验证 COM 连通性
- 新增 `MakeRelease.ps1` 一键发布脚本，自动提交、打标签并推送双远端
- 新增 GitHub Actions 发布流水线（`.github/workflows/release.yml`），推送 `v*` 标签后自动发布到 GitHub 与 Gitee
- 新增项目文件编码规则与编辑器配置（`.gitattributes`、`.vscode/settings.json` 等），保护 GBK 编码的 VBA 源文件不被 Git 转换
- 新增 `OpenUrlInBrowser` 函数，改用 Word `FollowHyperlink` 打开浏览器
- 新增 `BlindDeleteFile`、`BlindCopyFile` 封装文件操作，避免安全弹窗

### 变更

- 盲审发布改用 Word 默认文档路径配置，临时文件存放于文档目录
- 构建脚本支持 UTF-8/GBK 编码自动识别，并改为字节级读写，防止换行与编码转换
- 完善 README：补充版本发布流程、开发环境搭建问题排查、VBA 手工调试说明及受信任位置设置说明

### 修复

- 修复列表样式缩进位置偏移问题：移除样式创建时直接修改 `ListGalleries` 的逻辑，改用文档级 `ListTemplates`（`FixListStyleIndents`）修正缩进，重复执行时采用幂等写入
- 修复正文编号缩进样式中左缩进干扰编号位置的问题：将 `LeftIndent` 和 `CharacterUnitLeftIndent` 重置为 0
- 修复样式检查时因选中段落导致格式误应用的问题：新增 `TabStops.ClearAll` 与回滚快照机制
- 修复封面中遗留控件可被删除的问题，将其设置为不可删除
- 修复全新构建项目时可能遇到的错误，并补充代码注释

## [1.4.5] - 2025-09-26

### 修复

- 完善删除文中空格功能，补全缺失的中文标点和 Unicode 中文字符

## [1.4.4] - 2025-09-11

### 变更

- 自定义样式增加首行缩进和左侧缩进，应用样式时可覆盖论文原有的非法样式

### 修复

- 修复应用样式后显示域代码而非结果的问题

## [1.4.3] - 2025-08-28

### 新增

- 新增替换模板文件功能

### 变更

- 统一错误处理函数
- 同步更新 README 中的使用说明

## [1.4.2] - 2025-08-27

### 新增

- 新增在 Gitee 上检查更新的功能
- 新增开发者工具 `Documents/ImageMso-Full-List.xlsm`，便于快速查找 ImageMso 图标

### 变更

- 优化删除多余空格方法，提高运行效率
- 新增替换英文标点功能
- 停止 Git 对 `vbaProject.bin` 的跟踪

## [1.4.0] - 2025-08-26

### 变更

- 更新 README 中的 Ribbon 界面截图，补充 Office RibbonX Editor 使用说明
- 移除自定义选项卡中不需要的图标

## [1.3.14] - 2025-08-20

### 新增

- 新增“仅插入算法编号”功能
- 为插入算法、删除空格功能加入 Undo 支持

### 变更

- 将“论文标题 1”样式恢复为 Word 原始“标题 1”，编号跨章节后自动从 1 重新开始
- 补充缺失的论文算法标题样式与定义样式
- 更新部分菜单按钮图标（含“无缩序号”图标）及“关于”信息

### 修复

- 修复调用 Python 脚本时对返回状态的判断

## [1.3.0] - 2025-07-18

### 新增

- 新增自动构建脚本：`Build.ps1`（PowerShell）与 `makeVBAProjectFile.py`（Python），可直接由 VBA 源文件构建 `vbaProject.bin`
- 引入 `Version.txt` 管理版本号，构建时自动更新构建编号
- 新增学校规范模板与要求文档（`Documents` 目录）
- README 增加“开发说明”章节
- 完善面向用户的使用说明

### 变更

- 重构工程目录结构，模板文件移至 `Documents` 目录

### 修复

- 修复 `CheckEnsureStyles` 中自定义样式的检查与修复顺序，确保被依赖的样式先创建，避免在文档中途开始使用模板时从头创建样式出错

## [1.2] - 2025-07-16

### 新增

- 新增列表相关功能
- 新增删除多余空格功能
- 新增定义、定理、引理、推论四个题注
- 新增添加算法标题及表格功能

## [1.1.1] - 2025-07-14

### 新增

- 首个可用版本（包含 v1.1），提供论文模板及 Ribbon 自定义选项卡
- 新增“更新论文基础信息”等自定义功能，并为这些功能加入 Undo 支持（Undo 记录使用中文）
- 更新 Ribbon 中的显示信息

### 修复

- 修复部分函数名称调用错误

[2.0.0]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.4.5...v2.0.0
[1.4.5]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.4.4...v1.4.5
[1.4.4]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.4.3...v1.4.4
[1.4.3]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.4.2...v1.4.3
[1.4.2]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.4.0...v1.4.2
[1.4.0]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.3.14...v1.4.0
[1.3.14]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.3.0...v1.3.14
[1.3.0]: https://github.com/sk8boy/cuit_dissertation_template/compare/v1.2...v1.3.0
[1.2]: https://github.com/sk8boy/cuit_dissertation_template/tree/v1.2
