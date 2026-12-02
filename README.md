# 松果超级下载器 Songguo Super Downloader

一个给普通人用的 Windows 多任务下载器：粘贴链接就能下，文件走 aria2 多线程加速，视频页面链接走 yt-dlp 自动抓最高画质。不用装任何东西，解压双击就能用，缺的工具它自己下载备齐。

## 下载

- **GitHub Release（推荐）**：到本仓库 [Releases](../../releases/latest) 下载 `SongguoSuperDownloader-v18.zip`
- **百度网盘**：https://pan.baidu.com/s/136ikPkB3hbSOsHTOygvkzQ?pwd=ucpx 提取码：ucpx

下载后解压，双击 `start-downloader.vbs` 打开（没有黑框）。第一次打开会在桌面自动建一个带松果图标的快捷方式，以后双击它就行。

## 能做什么

- **下载文件**：粘文件直链，aria2 多线程下载；最多同时下 3 个，其余自动排队
- **下载视频**：粘 YouTube、B站、抖音等视频页面链接，自动下最高画质并合并成一个 mp4
- **断点续传**：关窗口、断网、点停止都不丢进度，双击任务行接着下
- **任务记录不丢失**：记录存在固定位置，关掉重开、升级新版本都在
- **失败原因看得见**：失败直接把原因写在列表里（403 链接过期、404 不存在、磁盘满……），不再只有一个「失败」
- **下完能直接打开**：「打开文件」「打开文件位置」按钮，双击已完成的任务也能打开
- **一键复制诊断日志**：出问题点「复制日志」，把日志粘给懂的人就能定位
- **完成提示音**：任务下完有语音提示，人不在电脑前也知道

## 使用要点

- GitHub、Hugging Face 这类链接请粘**原始链接**（跳转之前的地址），不要粘浏览器下载列表里复制的那种临时长链接——临时链接约 1 小时过期，粘了它下载器会当场拦下并告诉你该粘哪种
- YouTube 等国外站点先开代理（全局/TUN 模式）；B站、抖音等国内站点可直连
- 保存目录默认 `D:\g-工作文件\muse\下载`，可在界面里改

## 技术说明

- 界面：PowerShell + Windows Forms（`downloader.ps1`，由 `start-downloader.vbs` 无黑窗启动）
- 内核：aria2 1.37（文件）、yt-dlp + ffmpeg（视频），均在首次使用时自动下载到本地
- 任务记录与错误日志：`%LOCALAPPDATA%\SongguoDownloader\`（tasks.json / download-errors.log）

## 版本

当前版本 v18。更新历史见随包的 `README.txt`。

## 作者

青松设计 · [qingsong.ggff.net](https://qingsong.ggff.net)
