# 公众号文章导出 Word / TXT

把微信公众号文章**连同图片**一键导出为 Word（.docx），或导出为纯文字 TXT。提供三种互相独立的使用方式：浏览器插件、本地网页工具、常驻托盘快捷键助手。所有抓取与转换都在本机完成，文章内容不会上传到任何服务器。

## 功能特点

- **图文完整导出**：自动识别正文、标题、作者、发布时间，图片直接嵌入 Word，不再出现"复制文字图片丢失"的问题。
- **文章类型自动识别**：自动区分普通图文、图片消息（`appmsg_type=9`）和混合型文章，选用对应解析分支，正文和图片都不丢失（详见「实现说明 → 文章类型处理」）。
- **两种格式**：Word（含图片）、TXT（纯文字，保留图片地址）。
- **按标题命名**：文件名取自文章标题，重复导出自动追加时间后缀，不覆盖旧文件。
- **保存位置可配置**：默认直接放桌面，可在 `config.json` 中改成任意目录。
- **三种使用方式**：浏览器插件最轻便；本地网页工具支持自定义路径；托盘助手支持全局快捷键，适合在微信电脑版里复制链接后直接导出。
- **无需服务端**：插件完全在浏览器本地生成 docx/txt；本地工具只在本机运行一个小型 HTTP 服务。

## 方式一：浏览器插件（推荐）

支持 **Chrome、Microsoft Edge、360 极速浏览器**（均为 Chromium 内核）。装好即用，不需要启动 Python 或本地服务。

1. 打开浏览器扩展管理页：
   - Chrome：`chrome://extensions`
   - Edge：`edge://extensions`
   - 360 极速：菜单 → 工具 → 扩展管理（或 `chrome://extensions`）
2. 打开右上角「开发者模式」。
3. 点击「加载已解压的扩展程序」，选择本仓库的 `浏览器插件` 文件夹。
4. 工具栏出现蓝色「W」图标即安装成功，建议固定到工具栏。

使用时打开任意公众号文章页，点「W」图标，选择「导出 Word（含图片）」或「导出 TXT（纯文字）」，文件会保存到浏览器默认下载目录。

> **360 极速兼容**：旧内核只支持 Manifest V2。若加载时提示 `Manifest version 3 is not supported`，把 `manifest-mv2.json` 改名为 `manifest.json`（原文件先备份为 `manifest-v3.json`）后重新加载。
>
> 刚安装就导出时，请先刷新一次文章页，确保内容脚本已注入。

## 方式二：本地网页工具

双击根目录的 `启动导出工具.bat`。首次运行会自动安装依赖，随后浏览器打开工具页。程序在**后台托盘运行，不弹黑色 cmd 窗口**（也可直接双击 `后台启动-网页工具.vbs` 跳过依赖检查直接启动）。

- 粘贴文章链接 → 点「导出 Word」或「导出 TXT」。
- 「TXT 保存路径（可选）」留空则用配置目录，填写则只对本次导出生效。
- 结果区显示完整保存路径，并提供下载链接。
- 页面底部有「📌 导出到Word」书签，拖到书签栏后，在任意文章页点一下即可带着链接打开工具。
- 想关掉服务：右键托盘蓝色「W」图标 → 「退出」。

## 方式三：托盘快捷键助手

双击根目录的 `启动快捷键助手.bat`，它会在系统托盘常驻，**不弹黑色 cmd 窗口**（也可直接双击 `后台启动-快捷键助手.vbs` 跳过依赖检查直接启动）。

1. 在微信电脑版或浏览器里复制文章链接（带标题的分享文本也可以，会自动识别其中的 `mp.weixin.qq.com` 链接）。
2. 按快捷键导出：
   - **Word**：优先 `Ctrl+Alt+E`，被占用时依次尝试 `Ctrl+Alt+W`、`Ctrl+Alt+X`、`Alt+W`。
   - **TXT**：优先 `Ctrl+Alt+T`，被占用时依次尝试 `Ctrl+Alt+Y`、`Alt+T`。
   - 实际生效的组合显示在托盘图标的悬停提示上。
3. 导出完成后弹窗显示**完整文件名和路径**（15 秒自动关闭），不会自动打开文件夹。

托盘右键菜单可打开输出目录、编辑配置、查看日志、手动导出剪贴板文章（Word / TXT）。

> 如果当前聚焦的是以管理员身份运行的程序，热键可能被系统拦截，请用管理员身份启动助手。

## 配置

根目录 `config.json`：

```json
{
  "output_dir": "C:\\Users\\admin\\Desktop",
  "txt_output_dir": ""
}
```

| 字段 | 说明 |
| --- | --- |
| `output_dir` | Word 保存目录，默认桌面。 |
| `txt_output_dir` | TXT 保存目录，留空则与 Word 相同。 |

支持 `~` 和环境变量。修改后重启网页工具或托盘助手生效。托盘右键「编辑保存路径配置」可直接用记事本打开。

## 环境要求

仅本地工具（方式二、三）需要：

- Windows 系统
- Python 3.10+
- 依赖见 `requirements.txt`：`requests`、`beautifulsoup4`、`python-docx`、`Pillow`、`lxml`、`pystray`、`keyboard`、`pyperclip`

批处理脚本首次运行会自动 `pip install -r requirements.txt`。也可手动执行：

```bash
pip install -r requirements.txt
python wechat2word/app.py          # 启动网页工具
python wechat2word/hotkey_helper.py # 启动托盘助手
```

## 目录结构

```
.
├── README.md                 本说明
├── config.json               保存路径配置
├── requirements.txt          Python 依赖
├── 启动导出工具.bat           本地网页工具入口（含依赖检查）
├── 启动快捷键助手.bat         托盘助手入口（含依赖检查）
├── 后台启动-网页工具.vbs       无窗口启动网页工具（推荐）
├── 后台启动-快捷键助手.vbs     无窗口启动托盘助手（推荐）
├── wechat2word/
│   ├── exporter.py           文章抓取、docx/txt 生成核心逻辑
│   ├── paths.py              配置读取与输出目录解析
│   ├── app.py                本地 HTTP 服务与网页接口
│   ├── index.html            网页工具界面
│   ├── hotkey_helper.py      托盘图标、全局热键、剪贴板识别
│   └── hotkey_helper.log     运行日志（自动生成）
├── 浏览器插件/
│   ├── manifest.json         MV3 配置（Chrome / Edge / 新版 360）
│   ├── manifest-mv2.json     MV2 备用配置（旧内核 360）
│   ├── content.js            文章页正文提取
│   ├── export-core.js        图片抓取 + docx/txt 生成（后台与隐藏页共用）
│   ├── background.js         MV3 转发文章数据；MV2 直接生成并下载
│   ├── offscreen.html/.js    MV3 隐藏页（生成文件并下载，提供 URL.createObjectURL）
│   ├── popup.html/.js        扩展弹窗界面
│   ├── icons/                扩展图标
│   └── 安装说明.txt           插件安装说明
└── 输出/                      本地测试产物（可忽略）
```

## 实现说明

- 正文取自 `#js_content`，图片取 `data-src` 原图地址；非 PNG/JPEG 格式通过 Pillow 转为 PNG 后嵌入。
- 发布时间优先取页面 JS 变量 `var ct`，标题依次尝试 `#activity-name`、`og:title`、JS 变量、`<title>`、微信分享文本中的 `【标题】`。
- 超链接通过 OOXML relationship 写入 Word；图片按 `data-w` 限制最大显示宽度。
- 浏览器插件在本地抓取图片并构造 docx 的 ZIP/OOXML 结构；MV3 服务进程没有 `URL.createObjectURL`，因此通过 `offscreen` 隐藏页生成文件并下载。仅把文章文本和图片 URL 传给隐藏页（几 KB），大 docx 字节不经过扩展消息，避免图片多的文章触发 `Message length exceeded maximum allowed length`。
- TXT 中图片以 `[图片] 原图地址` 形式保留，表格用 ` | ` 分隔。
- 图片消息（`appmsg_type=9`）没有 `#js_content`，正文文字在 `cgiDataNew.desc`，图片在 `cgiDataNew.picture_page_info_list[].cdn_url`；两种导出方式都会检测这种结构并自动切换解析分支（浏览器端从页面 JS 文本正则提取，Python 端从原始 HTML 提取）。

### 文章类型处理

公众号文章并不都是同一种结构，工具会自动识别以下三类并选用对应的解析分支，确保正文和图片都不丢失：

| 类型 | 特征 | 正文来源 | 图片来源 |
|------|------|---------|---------|
| 普通图文 | 有 `#js_content`，`appmsg_type` 非 9 | `#js_content` | `#js_content` 内 `img[data-src]` |
| 图片消息 | 无 `#js_content`（或 `#js_content` 内无正文图），`appmsg_type=9`，`desc` 有内容 | `cgiDataNew.desc` | `cgiDataNew.picture_page_info_list[].cdn_url` |
| 混合型 | 带 `appmsg_type=9` / `picture_page_info_list`，但 `desc` 为空、`#js_content` 内有完整正文和图片 | `#js_content` | `#js_content` 内 `img[data-src]` |

类型判断规则（网页工具、托盘助手、浏览器插件三者一致）：
1. 有 `#js_content` 且其中含图片 → 按普通图文解析（混合型走这里，避免正文丢失）。
2. 否则尝试图片消息分支，且要求 `desc` 正文有效（≥20 字）。
3. 都不满足时按 `#js_content` 的纯文字内容解析；仍为空则报错。

补充要点：
- 图片消息的正文图中，`cdn_url` 后紧跟 `width` 的才是正文图，后跟 `is_uploader` 的是水印图，会被排除。
- 浏览器插件的 content script 运行在隔离世界，访问不到页面全局变量 `cgiDataNew`，注入 inline script 又会被微信页面 CSP 拦截；因此改为从 DOM 中 `<script>` 标签的文本里正则提取，兼容隔离世界与所有浏览器（Chrome / Edge / 360 极速）。
- 图片显示宽度按原始像素换算并限制最大宽度，避免早期「图片缩成 0.16cm 看不见」的问题。

## 常见问题

**看不到导出的文件？**
默认直接保存在桌面（或 `config.json` 指定的目录），导出成功的弹窗会显示完整路径。

**插件导出后文件是 0 字节？**
旧版本消息传递丢失字节数组，已修复；请重新加载扩展。

**插件提示 `Message length exceeded maximum allowed length`？**
这是旧版把整个 docx 字节数组通过扩展消息传给隐藏页导致的，图片多的文章（如纯图片消息）容易触发。v1.0.3 起改为隐藏页抓图并生成文件、只把一个很短的 blob URL 交回后台下载，大字节不再经过扩展消息。请重新加载扩展。

**托盘热键没反应？**
退出旧助手后重新启动；查看托盘右键「查看日志」，日志会记录热键注册、剪贴板识别、成功与失败原因。

**双击后还是弹 cmd 窗口？**
直接双击 `.vbs` 启动器（`后台启动-网页工具.vbs` / `后台启动-快捷键助手.vbs`），它们完全无窗口。`.bat` 会短暂显示窗口跑依赖检查，几秒后自动关闭，真正的程序在后台托盘运行。

**怎么关闭后台程序？**
右键托盘蓝色「W」图标 → 「退出」，或在任务管理器结束 `pythonw.exe` 进程。

**需要登录或已删除的文章能导出吗？**
不能。文章必须能公开访问，工具没有登录态，无法抓取需要鉴权的内容。

## 许可

仅供个人学习与备份文章使用。请尊重原作者版权，勿用于商业分发。
