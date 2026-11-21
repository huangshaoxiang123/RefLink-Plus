<p align="center">
  <img src="./banner.svg" alt="RefLink Plus — Zotero 安全交叉引用与定稿导出可点击 PDF 插件" width="100%">
</p>

# RefLink Plus — Zotero 交叉引用插件（主打导出可点击 PDF · Word & WPS 全平台）

> 专为 Zotero 论文写作与投稿定稿打造：**日常写作**点击角标秒跳参考文献、绝不破坏 Zotero Refresh；**论文定稿**一键生成**黑色字体、无下划线、保持原小上标不变**的内部书签链接，**导出 PDF 后审稿人/导师点击任意角标均可直达文末参考文献**！

用 Zotero 写学位论文或期刊投稿时，经常面临两个老大难问题：
1. **想让导出的 PDF 也能点击 `[1]`、`[2,5]` 角标直达文末参考文献**，提升外审、答辩和审稿人的阅读体验；
2. 网上常见的 **VBA 开源宏脚本** 或 **WPS 端 Zotero 插件自带的 `Citation Hyperlinks`** 一运行就会把正文所有角标**全部变成蓝色并带下划线**（甚至把小上标撑大成正文字号），严重破坏学位论文和期刊排版规范，且 `Citation Hyperlinks` **仅支持 WPS（Microsoft Word 官方插件没有）**。

**RefLink Plus** 通过**「写作模式 + Plus 定稿导出 PDF 模式」双模式设计**彻底解决上述痛点：
- **日常写作模式（启用/更新跳转 · 创建/更新）**：只在参考文献段落建立轻量书签（`RLX_`）并监听点击跳转，**绝不改动 Zotero 引文域**，零蓝字、零下划线、完整保留 `Zotero Refresh` 刷新；
- **Plus 专属「生成 PDF 跳转（定稿副本）」模式**：论文定稿另存副本后一键写入真实内部书签超链接，**自动锁定黑色字体、彻底去除下划线、完整保留原小上标字号**，导出 PDF 后全篇点击秒跳参考文献，排版与原稿丝毫不差！

---

## 一、核心功能对比（为什么选择 RefLink Plus？）

| 对比维度 | 传统 VBA 开源宏脚本 | Zotero（WPS 插件）自带 `Citation Hyperlinks` | [RefLink 标准版](https://github.com/huangshaoxiang123/RefLink) | **RefLink Plus（本版推荐）** |
| :--- | :--- | :--- | :--- | :--- |
| **支持平台** | 仅部分桌面版 Word（Mac/WPS 常报错） | **仅限 WPS**（Word 官方插件不支持） | Word & WPS（Mac / Win 全平台） | **Word & WPS（Mac / Win 全平台）** |
| **角标外观与论文排版** | **变蓝并带下划线**，常撑大或丢失上标 | **全部变蓝并带下划线**，破坏论文排版 | 保持原字体、小上标、黑色无下划线 | **写作与 PDF 模式均保持原字体、小上标、黑色、无下划线** |
| **定稿导出可点击 PDF** | 虽可导出，但满篇蓝字下划线 | 带蓝字下划线，且仅限 WPS | 仅支持软件内写作点击跳转 | **★ 一键「生成 PDF 跳转」：导出 PDF 点击直达文献且零蓝字变形** |
| **Zotero Refresh 刷新兼容** | 易失效或破坏引文域 | 刷新后易丢失或需反复重跑 | 原生兼容，不改写引文域 | **写作模式原生兼容；定稿另存副本执行，互不干扰** |
| **合并/范围/作者年份引文** | 经常漏跳或跳错编号 | 合并引文如 `[25,26]` 常整段混成一条蓝链 | 精准二次校验，合并引文逐项跳转 | **精准二次校验（编号 + 标题 / DOI / 作者年份），合并引文逐项分别跳转** |
| **拖动框选文字编辑** | 经常误触发跳转 | 直接点击易误触超链接 | 智能防误跳 | **智能防误跳，框选整段文字修改不干扰编辑** |
| **脚注 / 尾注引文** | 多不支持 | 支持有限 | WPS 版支持正文、脚注与尾注 | **WPS 版正文/脚注/尾注全支持（含 PDF 跳转）** |
| **隐私与安全** | — | — | 全程本地解析，绝不上传论文 | **全程本地解析，绝不上传论文正文、文件名或 Zotero 数据库** |

---

## 二、Plus 专属：3 步导出干净的可点击 PDF

1. **另存为定稿副本**：论文最终定稿准备送审、答辩或投稿前，先另存一份副本（如 `论文-定稿PDF版.docx`），原稿继续保留给日后 Zotero 改稿使用。
2. **点击「生成 PDF 跳转」**：打开定稿副本，点顶部 `RefLink 交叉引用` → **生成 PDF 跳转** 并确认。插件会在引文角标写入内部书签超链接，并**自动还原黑色、去下划线、锁住原小上标大小**。
3. **按对应平台导出 PDF**：
   - **Mac / Windows WPS**：点击 **文件 → 输出为 PDF**（或另存为 PDF）；
   - **Mac Microsoft Word**：点击 **文件 → 另存为 → 文件格式选 PDF → 务必勾选「最适合电子分发和辅助功能」**（切勿用系统“打印 → 存储为 PDF”）；
   - **Windows Microsoft Word**：点击 **文件 → 导出 → 创建 PDF/XPS**（切勿用“Microsoft Print to PDF”虚拟打印）。

> ✅ 导出的 PDF 在 macOS 预览、Adobe Acrobat、Edge、Chrome、WPS PDF 或微信内置阅读器中打开，点击正文角标即可瞬间跳转文末对应参考文献！

---

## 三、官方下载（Plus 安装包 + 图文 PDF 教程）

👉 前往 **[Releases 最新版本页](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest)** 或直接点击下表对应平台下载：

| 对应平台 | Plus 官方安装包 | Plus 图文使用教程 | 适用环境与说明 |
| :--- | :--- | :--- | :--- |
| **Mac · WPS 文字（Plus 版）** | [RefLink-0.6.1-macOS.zip](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-0.6.1-macOS.zip) (171 KB) | [图文 PDF 教程](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-Plus-Mac-WPS-Guide.pdf) | macOS 12+，正文 / 脚注 / 尾注全支持，纯离线运行 + 一键生成可点击 PDF |
| **Windows · WPS 文字（Plus 版）** | [RefLink-WPS-0.6.1-Windows.zip](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-WPS-0.6.1-Windows.zip) (151 KB) | [图文 PDF 教程](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-Plus-Windows-WPS-Guide.pdf) | Windows 10/11 + WPS 2019+，正文 / 脚注 / 尾注全支持，纯离线运行 + 导出可点击 PDF |
| **Mac · Microsoft Word（Plus 版）** | [RefLink-Word-0.6.1-macOS.zip](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-Word-0.6.1-macOS.zip) (31 KB) | [图文 PDF 教程](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-Plus-Mac-Word-Guide.pdf) | macOS 12+ + Microsoft 365 / Word 16.x（支持 WordApi 1.5），正文写作跳转 + 导出可点击 PDF |
| **Windows · Microsoft Word（Plus 版）** | [RefLink-Word-0.6.1-Windows.zip](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-Word-0.6.1-Windows.zip) (10 KB) | [图文 PDF 教程](https://github.com/huangshaoxiang123/RefLink-Plus/releases/latest/download/RefLink-Plus-Windows-Word-Guide.pdf) | Windows 10/11 + Microsoft 365 / 现代 Office 2021（支持 WordApi 1.5），正文写作跳转 + 导出可点击 PDF |

> 💡 **国内网络极速备用下载（百度网盘）**：如果校园网直连 GitHub 下载缓慢，可直接从百度网盘下载同款 Plus 安装包与 4 份高清图文 PDF 教程：
> - 链接：[https://pan.baidu.com/s/1NNXBZICjhqDhbZf_LA9yvA?pwd=h6rm](https://pan.baidu.com/s/1NNXBZICjhqDhbZf_LA9yvA?pwd=h6rm) &nbsp;|&nbsp; 提取码：`h6rm`
> - 网盘文件与 GitHub Release 完全一致，均附带 `.sha256` 完整性校验文件。
> - 如仅需日常软件内安全写作跳转（暂不需要导出可点击 PDF），可查看 [RefLink 标准版主页](https://github.com/huangshaoxiang123/RefLink)。

---

## 四、先装先测，满意再激活（Plus 一机一码 · 离线永久授权）

你可以**免费下载安装**并在自己的论文副本上试用 **「检查文档 / 检测」** 功能，确认插件能 100% 准确识别你的 Zotero 引文域与参考文献，再获取本机 **Plus 永久激活码（`RLKP-` 开头）**：

1. **下载与安装（约 2 分钟）**：按系统与软件下载上方对应安装包与图文 PDF 教程。
   - **Mac 用户注意**：首次双击安装器如提示“Apple 无法验证”，切勿点“移到废纸篓”，按 PDF 教程第二步进入 **系统设置 → 隐私与安全性 → 仍要打开** 即可放行。
   - **Windows 用户注意**：务必先**右键“全部解压缩”**再双击 `install.cmd`；若弹出蓝色 SmartScreen 提示，点 **更多信息 → 仍要运行** 即可。
2. **免费只读检测**：打开保留 Zotero 活动引文域的 `.docx` 论文副本，点击顶部 `RefLink 交叉引用` → **检查文档（WPS）/ 检测（Word）**，查看引文数量与匹配报告。
3. **永久离线激活**：点击 **启用/更新跳转（WPS）/ 创建/更新（Word）** 或 **生成 PDF 跳转**，复制弹窗中的**本机机器码**（形如 `RLD-XXXX-XXXX-XXXX`），添加作者微信获取专属 **Plus 永久激活码（`RLKP-`）** 或 `.txt` 激活文件。
   - 激活采用 **ECDSA 离线密码学校验**，一机一码**永久有效**，不按年订阅，后续小版本覆盖更新自动保留授权。
   - **Mac WPS 特别优化**：收到 `RefLink-Plus激活码-RLD-xxxx.txt` 后，直接点击激活窗口里的 **「导入激活文件 (.txt)」** 选中文件即可一步自动完成激活！
4. **已购标准版（`RLK1-`）老用户原地升级 Plus**：
   - 无需卸载重装！覆盖安装 Plus 包后直接点击 **「生成 PDF 跳转」**，弹窗会自动提示升级 Plus；将机器码发给作者补差价获取同机 `RLKP-` 码，粘贴或导入即可一键原地升级。

---

## 五、支持范围与隐私安全承诺

- **支持引文格式**：GB/T 7714、AMA、Nature、Vancouver、APA、Harvard 等数字制（单个、合并 `[2,5]`、范围 `[1–3]`）与作者-年份制（含 `2020a/b` 后缀、中英文无日期文献）。
- **文档要求**：需要保留 Zotero 活动引文域的 `.docx` 文件（已被 *Unlink Citations* 转为纯文本的文档无法解析）。
- **零上传隐私承诺**：
  - **WPS 版（Mac / Windows）**：100% 纯离线运行，不发起任何网络请求。
  - **Word 版（Mac / Windows）**：基于微软官方 Office 加载项架构，仅在首次加载时拉取静态前端界面；**论文正文、标题、文件名与 Zotero 数据库全程只留在你自己的电脑内存中，绝不上传任何服务器**。

---

## 六、常见问题速览

<details>
<summary><b>1. 导出 PDF 后点击角标没反应怎么办？</b></summary>
<br>
请检查 PDF 导出方式是否正确：
<ul>
  <li><b>Mac Word</b>：必须通过 <b>文件 → 另存为 → PDF</b> 并勾选 <b>「最适合电子分发和辅助功能」</b>，不可使用“最适合打印”或系统打印转 PDF。</li>
  <li><b>Windows Word</b>：请通过 <b>文件 → 导出 → 创建 PDF/XPS</b>（或“另存为 → PDF”），不可使用“Microsoft Print to PDF”虚拟打印机。</li>
  <li><b>Mac / Windows WPS</b>：直接通过 <b>文件 → 输出为 PDF</b> 即可完整保留内部超链接。</li>
</ul>
</details>

<details>
<summary><b>2. 在定稿副本运行「生成 PDF 跳转」后，还能还原或继续用 Zotero 改稿吗？</b></summary>
<br>
我们强烈建议<b>先另存一份定稿副本</b>再点「生成 PDF 跳转」，这样原稿 100% 保持纯 Zotero 状态可随时继续改稿和 <code>Zotero Refresh</code>。如果在副本里想撤销 RefLink 写入的内部链接与书签，点击工具栏 <b>清理本文件（WPS）/ 清理链接（Word）</b> 即可一键清理，且不会误删 Zotero 引文或外部网页链接。
</details>

<details>
<summary><b>3. 我之前买过标准版（RLK1-），装了 Plus 包能直接用 PDF 跳转吗？</b></summary>
<br>
标准版激活码（<code>RLK1-</code>）继续支持全部日常写作跳转功能，但「生成 PDF 跳转」需要 Plus 永久激活码（<code>RLKP-</code>）解锁。标准版老用户联系作者补差价后，用同台电脑的机器码换取 <code>RLKP-</code> 码粘贴或导入即可原地升级，无需重新配置。
</details>

<details>
<summary><b>4. Word 版和 WPS 版应该装哪一个？</b></summary>
<br>
日常用哪款软件定稿导出就装哪个（支持按需同时安装在不同软件里）：
<ul>
  <li><b>WPS 版</b>：支持正文、脚注与尾注引文（均支持导出可点击 PDF），纯离线运行零延迟，兼容 WPS 2019 及以上桌面版。</li>
  <li><b>Word 版</b>：支持正文引文（写作跳转与导出可点击 PDF），兼容 Microsoft 365 与现代 Office 2021 桌面版（需支持 WordApi 1.5，不支持旧版 Office 2016/2019 独立买断版）。</li>
</ul>
</details>

<details>
<summary><b>5. 遇到兼容问题如何反馈？</b></summary>
<br>
点击工具栏 <b>诊断信息（WPS）</b> 或 <b>关于/诊断（Word）</b> → 点 <b>复制内容</b>（已完全脱敏，不含论文内容与文件名），附带系统/软件版本提交 <a href="https://github.com/huangshaoxiang123/RefLink-Plus/issues">GitHub Issue</a> 或直接联系作者微信。
</details>

---

## 七、获取 Plus 永久激活码与技术支持

- **作者微信**：`hsx15299177861`（添加请备注 **RefLink Plus**）
- **问题反馈**：欢迎在本仓库 [Issues](https://github.com/huangshaoxiang123/RefLink-Plus/issues) 提交使用建议或兼容性反馈。

---

## 版权与许可声明

本软件（RefLink Plus）为**闭源商业授权软件（All Rights Reserved）**，详见 [LICENSE.txt](./LICENSE.txt)。本 GitHub 仓库仅用于官方安装包分发、使用文档展示与用户问题反馈，**未经作者书面许可，禁止对安装包进行逆向工程、反混淆、修改、去授权、二次打包或商业转售**。

> “Zotero” 是 Corporation for Digital Scholarship 的注册商标；“Microsoft Word” 和 “WPS” 分别是微软和金山办公的商标。RefLink 为独立第三方工具，与上述官方无隶属或背书关系。
