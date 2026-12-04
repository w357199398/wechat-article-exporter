# 公众号文章导出 Word / TXT

把微信公众号文章**连同图片**一键导出为 Word（.docx），或导出为纯文字 TXT。提供三种互相独立的使用方式：浏览器插件、本地网页工具、常驻托盘快捷键助手。所有抓取与转换都在本机完成，文章内容不会上传到任何服务器。

## 功能特点

- **图文完整导出**：自动识别正文、标题、作者、发布时间，图片直接嵌入 Word，不再出现"复制文字图片丢失"的问题。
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

双击根目录的 `启动导出工具.bat`。首次运行会自动安装依赖，随后浏览器打开工具页。

- 粘贴文章链接 → 点「导出 Word」或「导出 TXT」。
- 「TXT 保存路径（可选）」留空则用配置目录，填写则只对本次导出生效。
- 结果区显示完整保存路径，并提供下载链接。
- 页面底部有「📌 导出到Word」书签，拖到书签栏后，在任意文章页点一下即可带着链接打开工具。

## 方式三：托盘快捷键助手

双击根目录的 `启动快捷键助手.bat`，最小化窗口后它会在系统托盘常驻。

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
├── 启动导出工具.bat           本地网页工具入口
├── 启动快捷键助手.bat         托盘助手入口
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
│   ├── background.js         图片抓取、docx/txt 生成、下载
│   ├── offscreen.html/.js    MV3 隐藏页（提供 URL.createObjectURL）
│   ├── popup.html/.js        扩展弹窗界面
│   ├── icons/                扩展图标
│   └── 安装说明.txt           插件安装说明
└── 输出/                      本地测试产物（可忽略）
```

## 实现说明

- 正文取自 `#js_content`，图片取 `data-src` 原图地址；非 PNG/JPEG 格式通过 Pillow 转为 PNG 后嵌入。
- 发布时间优先取页面 JS 变量 `var ct`，标题依次尝试 `#activity-name`、`og:title`、JS 变量、`<title>`、微信分享文本中的 `【标题】`。
- 超链接通过 OOXML relationship 写入 Word；图片按 `data-w` 限制最大显示宽度。
- 浏览器插件在后台直接抓取图片并在本地构造 docx 的 ZIP/OOXML 结构；MV3 服务进程没有 `URL.createObjectURL`，因此通过 `offscreen` 隐藏页创建 blob URL 完成下载。
- TXT 中图片以 `[图片] 原图地址` 形式保留，表格用 ` | ` 分隔。

## 常见问题

**看不到导出的文件？**
默认直接保存在桌面（或 `config.json` 指定的目录），导出成功的弹窗会显示完整路径。

**插件导出后文件是 0 字节？**
旧版本消息传递丢失字节数组，已修复；请重新加载扩展。

**托盘热键没反应？**
退出旧助手后重新启动；查看托盘右键「查看日志」，日志会记录热键注册、剪贴板识别、成功与失败原因。

**需要登录或已删除的文章能导出吗？**
不能。文章必须能公开访问，工具没有登录态，无法抓取需要鉴权的内容。

## 许可

仅供个人学习与备份文章使用。请尊重原作者版权，勿用于商业分发。
