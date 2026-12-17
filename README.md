# 成都信息工程大学硕士学位论文模版

## 简介

本项目通过规范论文中的样式，并简化一些复杂操作，希望帮助学生提高毕业论文撰写效率。目前，仅支持在 Word 上的使用，已在 Word 2021 和 Word 2024 上测试可以正常执行。此外，模板还提供一键 “发布盲审版” 功能，可自动生成去除个人信息的盲审文档及对应的 PDF 文件。

## 论文模版使用说明

### 获取模板

- 从版本库上下载

  可以从 [Github](https://github.com/sk8boy/cuit_dissertation_template) 和 [Gitee](https://gitee.com/tiejunwang/cuit_dissertation_template) 上免费获得该模版。直接访问下面的链接，可下载模板的最新版本。

  https://github.com/sk8boy/cuit_dissertation_template/releases/latest

  https://gitee.com/tiejunwang/cuit_dissertation_template/releases/latest

- 从模板菜单中获取

  若你已经拥有模板，可以直接在 Word 的菜单 “毕业论文” 页面，找到 “获取更新” 下拉菜单，从中选择一个版本库连接进行下载。此外，可以通过 “检查更新” 按钮，从 Gitee 上检查是否有新的发布版本。

  ![Word菜单截图](Documents/Images/MenuFull.png)

- 更新模板

  当你已经下载了更新的论文模板，可通过 “毕业论文” 页面下的 “替换论文模板” 按钮，完成对模板文件的替换。单击按钮后，在弹出的文件选择窗口中，定位到更新的论文模板文件，选定后完成替换。

  **注意：** 直接下载的论文模板文件，通常包含有版本信息，例如 “成都信息工程大学硕士学位论文模板 v1.4.2.dotm”。此时会检查选中的模板文件的版本，如无法从模板文件中发现任何版本信息，或者版本较低，则将弹出警告信息。

### 论文模板样式说明

模版根据《（2025 年版）中文硕士学位论文模板》和《（2025 年版）中文硕士学位论文格式范例》两个文件，定义了如下样式。

![模板所有自定义样式](Documents/Images/StyleList.png)

其中，“论文”开始的样式为自定义样式，用户可在撰写论文时直接选用。此外，图中“AMDisplayEquation”和“AMEquationSection”两个样式，是安装并使用了 AxMath（公式编辑器，可替代 MathType，价格上有优势）之后添加的样式。

### 推荐第三方工具

为了便于论文撰写，建议安装公式编辑器和参考文献工具。

- 公式编辑器，推荐安装国产工具 [AxMath](https://www.amyxun.com/)，功能上和 MathType 相仿，价格上有明显优势。

- 参考文献工具，推荐使用 [Zotero](https://www.zotero.org/)，完全免费。对于参考文献引用、更新、格式设置均较友好。参考文献引用的样式，可直接使用“GB/T 7714-2015（顺序编码，双语）”，符合毕业论文的样式要求。

### 使用论文模板

作者可以通过以下两种方式使用模版。

1. 全新开始撰写学位论文

   若作者在开始撰写学位论文前就拿到了该模版，是最方便上手的情况。此时，在确保使用了最新版本后，可以通过双击模版文件（成都信息工程大学硕士学位论文模版 vX.X.X.dotm），使用 Word 程序创建一个新的学位论文文件。

   此时，可以参考下面的 “菜单使用” 说明，全新撰写一篇学位论文。

2. 学位论文已经写了好多

   如果你已经开始着手写论文，或者毕业论文已经将近完成，此时可通过下面方法应用该模版。

   - 使用 Word 打开毕业论文文件。

   - 通过 Word 的 “文件 - 选项” 功能，打开如下所示的 “Word 选项” 窗口。在该窗口中，选择 “加载项” 页面， 在 “管理” 的下拉列表中选择 “模版” 选项，单击 “转到” 按钮。

   ![Word选项窗口](Documents/Images/WordOptions.png)

   - 接下来，在打开的 “模版和加载项” 窗口中，默认情况下下，作者对论文应该使用的是 “Normal” 模版。此时，单击 “选用” 按钮，在弹出窗口中选中活动的该模板。单击 “确定” 按钮，关闭 “模版与加载项” 窗口。此时，该模版将应用到了作者的论文中。

   ![Word模版和加载项窗口](Documents/Images/ApplyTemplate.png)

   - 最后，打开 “毕业论文” 选项卡，单击 “模版检查恢复” 按钮，在作者的论文中创建必要的样式。

   **注意：** 这种情况下，因为论文中没有插入模版中控件，因此 “论文基础信息” 和 “更新正文页数” 功能将无法正常使用。若要使用该功能，需要从模板中将 首页、原创新声明页、中英文摘要页、目录页 插入到现在的论文中后，才能正常使用。

### 设为受信任位置（确保选项卡自动定位）

模板的 “毕业论文” 选项卡在打开时会自动切到前台，这依赖自定义功能区加载时的 `onLoad` 回调。若模板所在目录未被 Word 信任，打开时会弹出黄色安全警告条，此时宏处于禁用状态、`onLoad` 不会执行；即使随后单击 “启用内容”，Word 也只会解锁宏而**不会重新触发 `onLoad`**，导致选项卡停留在默认的 “开始” 页、不再自动切换。

解决办法：把存放模板 `.dotm` 的目录加入 Word 的受信任位置，让打开时无需再点 “启用内容”。

- 打开 Word → 文件 → 选项 → 信任中心 → 信任中心设置 → 受信任位置 → 添加新位置，选中存放模板的文件夹并确定。
- 加入后重新打开模板，将不再出现安全警告，“毕业论文” 选项卡会自动定位。

分发模板时，建议提醒使用者先完成上述设置，否则会遇到 “打开后不自动切到毕业论文选项卡” 的现象。

### 菜单使用

为了方便，将常用的功能集成到了 Word 的菜单上，分为 模板工具、题注相关、样式设置和模板相关四个功能区。

1.  填写基础信息

    为了规范论文封面（下图），一些基础信息设置成了控件，规范了样式，并且有些设置为不可直接编辑。

    ![模板封面](Documents/Images/CoverPage.png)

    为此，建议在首次打开模版时，通过菜单中 “论文基础信息” 按钮，打开基础信息填写窗口。

    ![基础信息窗口](Documents/Images/BaseInfo.png)

    填写上必要信息后，单击 “确定” 按钮可实现内容自动更新。

    对于封面上不需要的信息，如“其他导师”的导师姓名、职称控件可进行删除。

    基础信息填写后，下次打开将会提取之前填写的信息，方便后续进行作者进行更新，包括论文的中英文题目。

    这些基础性将会多次出现论文的不同地方。例如，在原创性声明页面，会替换模板中的 “论文中文题目” 和 “导师姓名”。

    ![独创性声明页面](Documents/Images/StatementPage.png)

    中英文摘要页面，论文的中英文题目将会替换 “学位论文中文题目” 和 “Disserattion in English” 内容。

2.  更新正文页数

    在论文中，正文页数定义为从 “第一章” 开始到 “致谢” 结束的页数。论文中有两个地方涉及到正文页数。一个是目录页上的 “论文总页数” 标记。

    ![目录页面](Documents/Images/ToCPage.png)

    另一个是论文正文中页脚的 “共 XX 页”。

    ![页脚](Documents/Images/PageFoot.png)

    当点击 “更新正文页数” 按钮后，会弹出如下窗口，提示输入第一章的标题。默认情况下，是 “绪论”。当作者更改了论文第一章标题后，需要在输入框中输入正确的第一章标题。单击 “确定” 按钮后将统计正文页数，提示结果，并对上述两个引用了正文页数的标签进行更新。

    ![更新正文页数弹窗](Documents/Images/StartFrom.png)

3.  删除多余空格

    当从网页或其他程序中拷贝内容到论文后，有时会在中英文之间、中文标点符号前后、段落开始和结束前后插入额外的空格。此时，可选中需要清楚空格的段落文字，单击该按钮，可清楚多余空格。

    **注意：** 本功能不会删除英文字符间的空格，因此不用担心将英文内容的样式弄乱。**若不选择任何内容，将对整个论文进行替换，请谨慎使用。**

4.  替换英文标点

    当需要替换中文字符间错误键入的英文标点时，可以直接选中可能出现的区域，单击该按钮实现。

    **注意：** 本功能不会替换英文字符间出现的英文标点，因此不用担心将英文内容的样式弄乱。**若不选择任何内容，将对整个论文进行替换，请谨慎使用。**

5.  插入图片和图编号

    图题需要出现的图片下发。首先，需要插入图片，并在样式列表中选择 “论文图” 样式。

    换行后，在图片下方为图键入标题。然后，将光标定位到图题开始处，单击 “插入图编号” 按钮。模板将会根据所在章节，自动生成 “图章节编号-图号 ” 样式的图编号。

    ![插入图片编号](Documents/Images/ImageExample.png)

6.  插入表和表编号

    表题需要出现在表格上方。所以，首先将光标定位在新行中，并单击按钮 “插入表编号”，让后在编号后方键入表题。此外，页可以先键入表题，然后将光标移动到表题开始处，单击按钮 “插入表编号” 完成表题编写。

    ![插入表格编号](Documents/Images/TableExample.png)

    插入表题后，另起一行，可根据需要插入表格。选中插入的表格，在 “表格样式” 中选择模板自带的 “三线表” 样式。并根据需要，在左边的 “表格样式选项” 中选择，表格是否包含标题行、第一列等信息。

    ![三线表](Documents/Images/ThreeLineTable.png)

    在表格中插入文字后，可选中整个表格，在样式列表中应用 “论文表格文字”，统一字体和段落样式。然后，在根据需要，调整对其。

7.  插入算法和算法编号

    模版提供的算法包括算法名称、输入、输出、伪代码四个部分。若需要在论文中插入整个算法，可单击 “插入算法模板” 按钮。此时，模版将自动插入一个带编号的算法模板，如下图所示。

    ![插入算法](Documents/Images/AlgorithmExample.png#pic_center)

    之后，可在算法编号后面键入标题，并在表格中键入相应内容。作者也可以根据需要，自行对算法表格进行调整。

    如希望像图和表一样，仅插入算法编号，可单击 “插入算法编号” 按钮。

8.  插入数学证明相关的题注

    为了描述一下数学问题，论文中可能会用到 定义、定理、引理、推论、问题等题注。通过单击相应的按钮，可完成相关内容插入，如下图所示。

    ![插入定义等](Documents/Images/DefLemmon.png)

9.  插入交叉引用

    上面 5 - 8 小节插入的编号项目，在 Word 中均被定义为 “题注”。若需要在正文中对上述插入的题注进行引用，可使用 “插入交叉引用” 功能。

    使用该功能，需要单击两次 “插入交叉引用” 按钮。

    - 首先，需要将光标定位到正文中需要插入 “交叉引用” 的位置，然后单击该按钮。

    - 然后，将光标定位到需要引用的题注上，例如 “图 3-1”、“定义 2-3”、“算法 4-1”等位置，最后在第二次单击该按钮，完成交叉引用的插入。

    插入交叉引用后，当题注的编号有更新时，只需要按 “F9” 功能键，就可完成相关引用的更新。

10. 样式设置

    - 标题样式

      定义了 1 ~ 6 级标题，若要应用标题样式，将光标定位到标题文字上方，单击该按钮后，可自动设定样式。其中，标题序号格式为 “第一章”、“1.1”、“1.1.1”。标题序号自动编号，不行键入。

      论文的目录会根据标题自动生成，生成时默认只有前三级标题会显示在目录中。

    - 列表样式

      为了方便使用，模板定义了 “无序列表”、“有序列表”和“无缩序号” 三种形式的列表，如下图所示。

      ![列表样式](Documents/Images/ListExample.png)

            - 无序列表： 以 实心原点 为开头，后面文字自动缩进对齐。

            - 有序列表： 以 "1." "2." 形式开头，自动编号，后面文字自动缩进对齐。

            - 无缩序号： 以 “(1)” “(2)” 形式开头，自动编号，后面文字保留 “论文正文” 样式，会被缩进。

      以上三种列表形式，作者可根据实际需要进行选则。通过选中相应的文字段落，单击对应的按钮，可完成列表样式设置。

      上述三个列表，实际上都是 “多级列表”，可以通过单击 “提升级别” 和 “降低级别” 按钮，对列表的级别进行修改。对于 “无序列表”，提升和较低级别，将影响开头的符号和缩进量；对于其他列表，将会影响开头的编号和缩进量。

      对于 “有序列表” 和 “无缩序号”，将光标定位到需要修改编号顺序的段落,然后单击 “切换序号” 按钮，实现在 “连续编号” 和 “重新开始编号” 直接进行切换。

    - 论文正文

      选中需要应用 “论文正文” 样式的文字，单击 “论文正文” 按钮，可将选中文字的样式修改为论文正文。也可以在选中文字后，在样式列表中选中 “论文正文” 样式进行使用。

    - 源代码

      选中需要应用 “论文程序代码” 样式的文字，单击 “源代码” 按钮，可将选中文字的样式修改为论文程序代码。也可以在选中文字后，在样式列表中选中 “论文程序代码” 样式进行使用。

      ![论文程序代码样式](Documents/Images/SourceCodeExample.png)

11. 模版项目

    当作者对模板中自定义代码进行了修改，或者因为带格式粘贴其他文字内容后，使得模板中自定义样式发生了变化，可通过单击 “模版检查恢复” 按钮，对自定义样式进行恢复。

    同时，该功能还将恢复文件的 “页面设置” 参数，包括页面大小、页边距、装订线等设置。

### 发布盲审版（盲评版）

论文定稿后，可在 “毕业论文” 选项卡的 “模版工具” 组中单击 “发布盲审版” 按钮，一键生成用于盲审（盲评）的匿名版本。该功能只在副本上操作，原文档不会被修改；完成后会弹窗提示盲审文档与同名 PDF 的保存路径。

操作前请确认：

- 请在论文正文文档中点击按钮，不要在模板文件（.dotm）本身上操作；
- 原文档应已保存到本地磁盘且没有未保存的修改。若文档处于 OneDrive 等联机状态，请先将其另存到本地磁盘；此时输出目录会自动回退为 Word “文件 - 选项 - 保存 - 默认本地文件位置” 中配置的目录；
- 对普通的 .docx 论文，若同名的盲审文件已存在，会询问是否覆盖。

盲审版的生成依据为 Documents 目录下的《中文盲评版硕士学位论文格式范例》与《关于论文封面 “学科领域” 填写及盲评版的准备的说明》，生成时会自动完成以下处理：

- **封面**：删除 UDC、编号等标识，以及表格中 “姓名、学号、学院、第一导师、其他导师” 等含个人信息的行，保留分类号、密级、中英文题目、学科领域等字段；同时将 “论文完成时间” 改为 “申请学位时间”；
- **声明页**：重建为 “成都信息工程大学 硕士学位论文原创性声明” 与 “成都信息工程大学 硕士学位论文版权使用授权书” 两个标题及签名横线；
- **研究成果页**：只保留 “1、学术论文（略）”、“2、科研项目（略）”、“3、专利与获奖（略）”；
- **致谢**：只保留 “（略）”；
- 自动刷新相关域并重算正文页数（“论文总页数”）。

盲审文档的文件名取自封面内容控件中的 “学生学号” 和 “论文中文题目”，格式为 “学号_论文中文题目.docx”；两者只有一项时使用该项，都取不到时回退为 “原文件名_盲审.docx”，名称中的非法字符与控制符会被自动过滤。同名的 PDF 文件会一并导出到同一目录。

**注意：** 该功能依赖模板的标准节结构（第 1 节封面、第 2 节声明页、倒数第 2 节研究成果、最后一节致谢），请在基于本模板创建的论文中使用。盲审版封面不再包含 “学生姓名、学号、导师” 等个人信息控件，在盲审文档上再次打开 “论文基础信息” 窗口时，缺失的字段会被自动忽略，不会报错。

## 开发说明

如果你希望在本项目工作基础上，继续进行二次开发或贡献，可以参考下面说明搭建开发环境。

### 工程目录结构和文件说明

```
├───.gitattributes              # 锁定各文件的换行符与编码处理方式，防止 Git 改写源码字节
├───.gitignore                  # 忽略 vbaProject.bin 等构建产物与 Office 临时锁文件
├───.github\workflows
│   └───release.yml             # 自动发布流水线：推送 v* 标签后在 GitHub 和 Gitee 同步创建 Release
├───Build.ps1                   # 构建工程的主脚本，使用 PowerShell 实现，支持 -Major/-Minor/-Patch 版本升级
│                               # 开关，-SkipEnvCheck 可跳过构建环境检查
├───LICENSE                     # 本项目使用 GPL v3 的开源协议
├───MakeRelease.ps1             # 一键发布脚本（备用），自动提交改动、打标签并推送双远端，Release 由流水线创建
├───makeVBAProjectFile.py       # 构建工程的次脚本，使用 Python 实现，用来生成
│                               # vbaProject.bin 的 VBA 工程文件
├───README.md                   # 说明文件
├───requirements.txt            # makeVBAProjectFile.py 所依赖的库
├───Version.txt                 # 记录当前发布的版本号
├───Documents                   # 模板相关文档目录，包括学校的论文规范、盲评版格式范例与
│                               # 说明文件及相关图片。其
│                               # 下的 cuit_dissertation_template.dotm 文件不能删除
├───Release                     # 模板发布产物目录，存放各版本的 DOTM 发布文件
└───Source                      # 工程源代码目录
    ├───CustomUI                # Ribbon 所依赖文件目录，可通过RibbonX Editor打开
    │   ├───customUI14.xml      # Word 生成自定义选项卡的定义文件
    │   ├───images              # 所有选项卡上按钮所需的自定义的图标文件
    │   └───_rels               # Ribbon 所需的关联文件
    └───VBAProject              # 所有在 Word 中定义的 VBA 宏功能定义目录
        ├───BaseInfoForm.frm    # 论文基础信息弹窗
        ├───BaseInfoForm.frx    # 论文基础信息弹窗
        ├───CUITMacro.bas       # 主要 VBA 宏定义的模块文件
        ├───ThisDocument.cls    # 每个 Word 文件自带的 VBA 类文件
        └───vbaProject.bin      # 将前面4个文件打包后生成的 VBA 项目文件
```

### 构建项目

本项目使用了 PowerShell 和 Python 两个脚本系统进行构建。其中，PowerShell 使用的是 5.1 版本，Python 使用的是 3.12 版本。

1.  开发环境

    - 建议使用 [Visual Studio Code](https://code.visualstudio.com/download) 作为主体开发工具，进行版本管理和代码编程。在 VS Code 中编辑 VBA 代码，建议安装 VBA 和 VBS Formatter 两个插件。
    - 建议使用 [PyCharm](https://www.jetbrains.com/pycharm/download/?section=windows) 作为 Python IDE 对部署脚本（makeVBAProjectFile.py）进行修改。**注意：** 需要首先安装 requirements.txt 中的依赖包。（PyCharm 可以通过学校的邮箱申请教育版的免费使用）
    - 使用 Word 自带的 Microsoft Visual Basic for Applications 对 VB 代码进行开发和调试。
    - 使用 [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor) 对自定义选项卡进行设计开发。可参考微软的[这篇文章](https://learn.microsoft.com/en-us/office/vba/library-reference/concepts/customize-the-office-fluent-ribbon-by-using-an-open-xml-formats-file)学习基本的定制化方法。
    - （选用）使用 [HxD](https://mh-nexus.de/en/hxd/) 查看文件内容，当出现文件编码格式错误时可以使用。

2.  文件编码要求

    - 默认情况下，项目中的源文件采用 UTF-8（无 BOM）进行编码。
    - CUITMacro.bas、BaseInfoForm.frm、ThisDocument.cls：这 3 个 VBA 源文件必须采用 GBK 编码（文件中含中文注释与中文字符串），否则在导入 Word 后，中文会出现乱码。其中 makeVBAProjectFile.py 在读取 ThisDocument.cls 时会自动识别 UTF-8 / GBK 编码。
    - Build.ps1、MakeRelease.ps1：所有 PowerShell 脚本必须采用 utf8bom （UTF-8 带 BOM） 编码，否则终端上输出的中文将会是乱码。
    - 上述要求由项目根目录的 .gitattributes 固化：VBA 源文件标记为 -text，Git 按字节原样存取，不做换行符与编码转换；*.ps1 标记为 text eol=crlf，仓库内存 LF、工作区检出 CRLF，BOM 作为内容首字节随之保存。
    - **注意：** .gitattributes 只能阻止 Git 改写文件，既不能把 UTF-8 转成 GBK，也无法替你写入 BOM。编码仍需由编辑器维持，对应配置见 .vscode/settings.json（VS Code）与 .idea/encodings.xml（PyCharm）。

3.  构建工程

    在 VS Code 的终端上，执行一下命令，可对工程进行发布。

        .\Build.ps1 -CleanBeforeBuild

    其中，可根据需要确定是否使用 “-CleanBeforeBuild” 选项。

    版本号存放在 Version.txt（格式为 Major.Minor.Patch），构建时自动递增，可通过开关控制升级位（三者互斥，只能用一个）：

        .\Build.ps1 -Major    # 1.4.5 -> 2.0.0，主版本号 +1，低位清零
        .\Build.ps1 -Minor    # 1.4.5 -> 1.5.0，次版本号 +1，patch 清零
        .\Build.ps1 -Patch    # 1.4.5 -> 1.4.6，修订号 +1（不传开关时的默认行为）

    构建成功后，Version.txt、CUITMacro.bas 中的版本常量和 Release 目录下的 DOTM 产物会同步更新为新版本号；若后续步骤失败，Version.txt 与 CUITMacro.bas 会自动回滚。

    构建依赖本机 Word COM，`Build.ps1` 开头已内置环境检查：WPS 主程序（`wps`/`wpp`/`et`）仍在运行会直接拒绝构建；Microsoft Word 未运行则自动启动并轮询 COM 直到连上真 Word 才继续，原理见下文 “搭建开发环境遇到的问题” 第 3 条。CI 等无 Word 环境可用 `-SkipEnvCheck` 跳过该检查。

4.  工程构建过程

    - 将 Documents/cuit_dissertation_template.dotm 文件解压到 Windows 的临时目录(可在资源管理器地址栏中输入 %TEMP% 快速访问)，在临时目录下创建 WordTemplateBuild 目录对工程进行构建。
    - 添加 CustomUI 组件。将 Source/CustomUI 目录下的内容，复制到 WordTemplateBuild\cuit_dissertation_template.dotm 目录下，替换原有的自定义选项卡内容。
    - 构建 VBA 组件。通过 makeVBAProjectFile.py 脚本，借助 win32com.client 库构建一个临时的 Word 文件（temp.docm），并将 Source/VBAProject 下的 4 个文件添加到该文件中。最后从临时文件中析出 vbaProject.bin 文件，保存到 Source/VBAProject 目录下。
    - 添加 VBA 组件。将 Source/VBAProject/vbaProject.bin 文件添加到 WordTemplateBuild\cuit_dissertation_template.dotm\word 目录，替换原有的 VBA 工程文件。
    - 创建新的 Dotm 文件。在 Windows 临时目录下，将 WordTemplateBuild\cuit_dissertation_template.dotm 重新构建（压缩成 ZIP 文件）成一个 Word 模板文件，并在文件名称后加上新发布的版本号。

    理解上述构建过程，对后续问题跟踪和错误调试都有帮助。

### 版本发布流程

本项目提供两条发布路径，最终效果一致（GitHub 与 Gitee 两侧同步出现 Release 并附带 DOTM 产物）：

-   **流水线自动发布（推荐）**：本地只负责构建、提交、打标签并推送到 GitHub，其余工作全部交给 GitHub Actions；
-   **脚本一键发布（备用）**：运行 `MakeRelease.ps1`，一条命令在本机完成自动提交、打标签与双远端推送，Release 仍由流水线创建。

两种方式均为幂等设计且最终都由流水线发布：标签一旦推送到 GitHub 就会触发流水线，手工或脚本执行皆可。以下以 1.4.5 升级到大版本 2.0.0 为例。

1.  公共前置

    - GitHub 仓库页面 → Settings → Secrets and variables → Actions → New repository secret，添加 `GITEE_TOKEN`，值为 Gitee 私人令牌（Gitee → 设置 → 安全设置 → 私人令牌，需勾选 `projects` 权限）。仅走流水线发布时需要。
    - 走脚本发布时，本机不需要任何令牌——`MakeRelease.ps1` 只做提交、打标签与推送（git over SSH），Release 由流水线创建；但 GitHub 仓库的 `GITEE_TOKEN` secret 仍然必须（第 1 条），否则 Gitee 侧不会出现发行版。
    - 本机 `main` 分支默认跟踪 GitHub（origin）。若从 Gitee 克隆的工程，先执行：`git branch --set-upstream-to=origin/main main`。

2.  本机构建

        .\Build.ps1 -CleanBeforeBuild -Major

    可根据需要添加参数 -Major、-Minor、-Patch，其中默认是发行补丁（-Patch）。构建环境检查由脚本自动完成，见上文 “构建工程”。

3.  核对产物

    - Version.txt 内容为新版本号（例如：2.0.0）；
    - Release 目录下存在 “成都信息工程大学硕士学位论文模板v2.0.0.dotm”；
    - CUITMacro.bas 中 `Const Version = "v2.0.0"`；
    - 大版本建议用 Word 打开产物抽检 Ribbon 菜单和编号功能。

4.  提交

    下面是一种可能的提交命令：

        git add Version.txt Source/VBAProject/CUITMacro.bas "Release/成都信息工程大学硕士学位论文模板v2.0.0.dotm"
        git commit -m "release: v2.0.0"

完成以上公共步骤后，二选一执行：

**流程 A：打标签推送，交给流水线（推荐）**

1.  打标签并推送到 GitHub（同时触发流水线），再补齐 Gitee 代码：

        git tag -a v2.0.0 -m "Release v2.0.0"
        git push origin main v2.0.0
        git push gitee main

    标签到达 GitHub 即触发流水线；推 Gitee 只需补代码，标签由流水线自动同步。

2.  验证：GitHub 仓库 → Actions → “Release on Tag” 运行全绿；GitHub Releases 与 Gitee “发行版” 页面均出现 v2.0.0 并附带 DOTM 下载。

3.  失败排查：

    | 失败步骤 | 常见原因 |
    | --- | --- |
    | Locate build artifact | DOTM 产物未随第 4 步提交进仓库 |
    | Push tag to Gitee | `GITEE_TOKEN` 未配置、无 projects 权限或已过期 |
    | Create Gitee Release | Gitee API 令牌/网络问题，查看 Actions 日志中的报错信息 |

    修复原因后可在 Actions 页面 Re-run job 重跑：已存在的 GitHub/Gitee Release 会被复用，不会重复创建。

**流程 B：运行 MakeRelease.ps1 一键发布（备用）**

1.  执行脚本：

        .\MakeRelease.ps1                # 默认发布 Version.txt 里的版本
        .\MakeRelease.ps1 -Version v2.0.0 # 也可显式指定；另可选 -TargetBranch 指定分支（缺省当前分支）、-Message 覆盖提交信息

    脚本依次完成：确定目标版本（未传 -Version 时读 Version.txt）→ 前置核对（双远端存在、Git 身份已配置、Version.txt 与 CUITMacro.bas 版本常量和该版本一致、Release 目录下已有对应版本的 DOTM 产物）→ 若工作区有修改或新增文件则 `git add -A` 全部提交（提交信息默认 `release: v2.0.0`，.gitignore 规则自动生效），干净则跳过直接打标签 → 创建标签（已存在则跳过）→ 推送分支和标签到 origin（触发流水线）→ 推送分支到 gitee 补齐代码。

2.  后续与流程 A 相同：标签到达 GitHub 后由流水线创建两侧 Release，按脚本末尾输出的三个 URL 验证 Actions、GitHub 与 Gitee 的发布结果。

    脚本不调用任何平台 API，本机无需配置令牌；任一环节失败修复后直接重跑同一条命令即可（全程幂等）。仅推送 GitHub 失败时，也可确认改动已提交后改走流程 A 手工推送。

### VB 代码的开发与调试

1.  打开 Word 的开发工具选项卡。

    通过 Word 的 “文件 - 选项” 功能，打开如下所示的 “Word 选项” 窗口。在该窗口中，在左侧选择 “自定义功能区” 页面， 在 右侧的 “主选项卡” 下选中 “开发工具” 选项，单击 “确定” 按钮。

    ![打开开发工具选项卡](Documents/Images/DevTools.png)

    此时，将在 Word 的主选项卡上增加 “开发工具” 功能。在其下的 “代码” 组中单击 “Visual Basic” 按钮，可以打开自带的 Microsoft Visual Basic for Applications 应用，对模板中的 VB 代码进行编辑。

2.  调试 VB 代码

    此时，在 Microsoft Visual Basic for Applications 中编辑的 VB 源代码，和 Source\VBAProject 中的 ThisDocument.cls、CUITMacro.bas 和 BaseInfoForm.frm 中的代码是相同的。

    可以和其他开发语言的 IDE 一样，在 VB 代码中设置断点、监视器等方式，进行跟踪和调试。**注意：** 若需要最终在工程中生效，需要将修改调试正确的代码，复制一份到本工程中，才能最终发布。否则，只会对当前打开正在使用的学位论文模板才有效。

3.  编码时的约定

    本项目中的 VB 代码，遵循如下约定：

    - 对于直接被自定义选项卡上按钮调用的 Sub，统一声明为 Public，函数名称以 \_RibbonFun 结尾。
    - 对于被其他方法调用的函数，声明为 Private。
    - 所有直接被按钮调用的函数，主体操作需要添加到 Word 的 Undo 堆栈中。通过下面代码实现：

            ' 开始 UndoRecord
            Set ur = Application.UndoRecord
            ur.StartCustomRecord "应用XXX操作"

            ' 添加需要的操作序列

            ' 结束操作，关闭 UndoRecord
            Application.ScreenRefresh
            ur.EndCustomRecord

4.  手工把 .bas 代码粘回 VBE

    在没有条件重新构建（`Build.ps1`）时，可以将 `CUITMacro.bas` 里的代码直接复制、粘贴到正在使用模板的 VBE 模块中进行调试。但需要注意：`.bas` 文件的第一行 `Attribute VB_Name = "CUITMacro"` 是 Word 在“文件导入”时才会用到的属性声明，并不是合法的 VBA 语句。手动粘贴时必须先删掉这一行，否则该模块会报编译错误。（`BaseInfoForm.frm` 等窗体文件含有 `Attribute` 声明与控件定义，不适合直接粘贴，只能通过“文件导入”还原。）

    **提醒：** 手工粘贴只对当前打开的模板生效；要让修改在工程中永久生效，仍需同步回 `Source\VBAProject` 并重新构建发布。

### Word 自定义选项卡开发

使用 [Office RibbonX Editor](https://github.com/fernandreu/office-ribbonx-editor) 对自定义选项卡进行设计开发。

**注意：** 在使用 Office RibbonX Editor 打开 Word 模板时，首先需求确保该模板没有被 Word 或 WPS 打开，如果打开了请先关闭；其次，首次使用 Office RibbonX Editor 打开模板前，需要使用 Word 对该模板进行编辑并保存一次，方能正确查看其中的内容。

### 搭建开发环境遇到的问题

如果重新搭建一个全新的开发环境，可能会遇到一些问题。

1. Pycharm 中无法运行 makeVBAProjectFile.py

    这个通常是因为本地安装的 Python 版本和代码库中虚拟环境（.venv）中的版本不一致导致的。可以删除工程中的 .venv 目录，根据本地 Python 重新生成一个新的虚拟环境即可解决问题。

2. 运行 makeVBAProjectFile.py 时报错 “'Microsoft Word', '到 Visual Basic Project 的程序访问不被信任。”

    这个通常是因为 Word 的安全设置阻止了对VBA项目的访问。可以通过如下步骤解决：
        - 打开Word应用程序

        - 点击 文件 → 选项

        - 选择 信任中心 → 信任中心设置

        - 选择 宏设置

        - 勾选 "信任对VBA工程对象模型的访问"

        - 点击 确定 保存设置

    如 ![下图](Documents/Images/FixProbVBNotTrusted.png) 所示。

3. 运行 Build.ps1 时报错 `-2146959355（CO_E_SERVER_EXEC_FAILURE）`，或 `Dispatch('Word.Application')` 无法创建 Word

    当电脑上同时装有 WPS 和 Microsoft Word 时，WPS 可能会接管 `Word.Application` 这一 COM 入口：注册表中 `Word.Application`（含 .8/.12/.16 各版本 ProgID）都指向 WPS 的 `wps.exe /Automation`。脚本里的 `win32.Dispatch('Word.Application')` 因此会去启动 WPS 的自动化服务器，而从 64 位 Python 经 DCOM 拉起 WPS 常常失败，报“服务器运行失败”。这并不代表本机没有安装 Word，真正装好的 `WINWORD.EXE` 只是被 WPS 遮蔽了入口。

    **解决办法（已固化进 `Build.ps1` 的构建环境检查）：** 只需彻底关闭 WPS 主程序进程（`wps`/`wpp`/`et`/`wpsoffice`；`wpscloudsvr`、`ksolaunch` 等自启动后台服务不注册 ROT，无需管），然后直接运行 `.\Build.ps1`。脚本会先确认 WPS 主程序已退出，Word 未运行时按注册表 App Paths 找到 `WINWORD.EXE` 并启动，随后用 Python 轮询 `GetActiveObject('Word.Application')` 校验连通对象的 `Path` 属于真 Word——进程出现不等于已注册进 ROT，实测还需约 1.6 秒，脚本给到 20 秒上限，超时才报错退出。这样 `Dispatch` 内部第一步（按 ProgID 连接已运行对象）连到的是真实 Word 实例，从而绕开有问题的 WPS 自动化入口。

    可先用下面的 Python 片段确认连接到的究竟是谁（`Path` 指向 `Microsoft Office\root\Office16` 才是真实 Word）：

        import win32com.client as w
        app = w.GetActiveObject('Word.Application')
        print(app.Name, app.Path)

    若想根治，可在 WPS 的设置中关闭其对 Microsoft Office 组件（Word COM 自动化）的兼容接管，或将系统默认的 Office 程序设为 Word。

## 致谢

本模版的开发灵感来源于 [Springer](https://www.springer.com/gp/computer-science/lncs/conference-proceedings-guidelines) 发布的会议论文模板 [Microsoft Word Proceedings Templates](https://resource-cms.springernature.com/springer-cms/rest/v1/content/19238706/data/v5) ，使得我从中了解并开始学习如何在 Word 中加入自定义的 Ribbon 选项卡，以及如何基于 VBA 制作 Word 模板的宝贵经验。

开发过程中，还参考借鉴了 Github 上的另外两个开源项目：

- [InsertCrossReferencesComfortably：](https://github.com/boar24/InsertCrossReferencesComfortably)基于该项目，实现了插入交叉引用功能。该项目中提供了丰富的功能，包括插入章节、页码、书签等功能，本模版开发中仅使用了插入 图编号和表编号 的功能。

- [HandyRefVBA：](https://github.com/shishouyuan/HandyRefVBA)借鉴了该项目中的经验，实现了模板中 “关于” 和 “获取更新” 两个菜单。同时，该项目页实现了一种不同的插入交叉引用方式，单考虑到 AxMath 和 MathType 插入引用时的使用习惯，最终选用了前面一种实现方式。

## 有用的链接

- 微软官方的 Word VB 开发文档
  https://learn.microsoft.com/en-us/office/vba/api/overview/word

- Office 自带的选项卡图标
  https://bert-toolkit.com/imagemso-list.html

- 微软官方关于 VBA 项目文件格式规范
  https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-ovba/575462ba-bf67-4190-9fac-c275523c75fc
