# Steve_Alex · 项目主页

以本地为蓝本维护的作品集仓库：`index.html` 是作品主页，另含可直接在浏览器运行的本地工具、作品封面与截图资源。

## 项目一览

| 项目 | 简介 | 本地入口 |
| --- | --- | --- |
| cuty | 一个可自定义外观的桌宠软件 | 主页展示 |
| HTML实时编辑 | 网页编辑工具 | `editor_3.0.html`（立即体验） |
| HDMI app | 把手机变成显示器，搭配采集卡和HDMI线使用的手机端app | 主页展示 |
| 二维码生成器 | 二维码生成工具 | `QRcode.html`（立即体验） |
| PPT辅助 | 辅助制作ppt的软件，用于根据大纲一键生成PPT以及自动为PPT里的元素加上随机动画 | 入口页 `PPT.html`（本地缺失） |
| 航行模拟 | 模拟船长，在广阔无垠的海面上自由航行 | 入口页 `SHIP_GO.html` / `SHIP.html`（本地缺失） |
| 关于米环表盘 | 已经完工的表盘和一些制作表盘能用到的工具，调试设备为米环10 | 入口页 `BAND.html`（本地缺失） |

> 上表内容来自 `index.html` 的 7 个作品卡片。主页里还引用了一些本地暂未包含的入口页与轮播图，`project_hub.py` 的「资源提示」会逐项列出。

## 项目汇总 GUI（`project_hub.py`）

![项目汇总界面预览](project_hub_preview.png)

用一个 PyQt5 窗口汇总主页里的全部作品，界面沿用 `animation_adder.py` 的薰衣草玻璃拟态风格。

- 实时解析 `index.html`：名称、简介、封面与 `data-covers` 轮播图、入口链接
- 左侧作品列表切换，右侧大图预览 + 简介 + 素材数量；点击缩略图切换主图
- 「立即体验 / 体验精简版 / 体验完整版」等按钮用默认浏览器打开本地可用的页面；「打开文件夹」直达项目目录
- 「资源提示」指出本地缺失的入口页与轮播图，「可用素材」显示实际可用数量
- 底部展示 Git 分支、最新提交与工作区状态，带进度条、状态与实时日志
- 「同步到 GitHub」：`git add -A` → 有改动时自动提交 → 推送当前分支
  - 默认勾选「以本地为蓝本（覆盖远程）」：先 `git fetch`，再 `git push --force-with-lease`，使远程与本地一致
  - 取消勾选则只做普通快进推送，远程有分叉时会被拒绝
- 右上角可一键「刷新」「项目主页 ↗」「GitHub ↗」

### 运行

```powershell
python -m pip install PyQt5
python project_hub.py
```

仅依赖 PyQt5 与系统自带的 Git（Git 同步功能需要）。`project_hub.py` 需与 `index.html` 放在同一目录。

## 命令行同步（`0.py`）

不想打开 GUI 时，也可以用命令行把本地作为蓝本强制推送到 GitHub：

```powershell
python 0.py -y                              # 当前目录，推送到 origin 的当前分支（--force）
python 0.py ./projects --branch main        # 指定目录与分支
python 0.py ./projects --force-with-lease   # 更谨慎的强制推送
```

## 主要文件

- `index.html`：作品主页（薰衣草主题、卡片轮播、滚动动效）
- `editor_3.0.html`：HTML 实时编辑器
- `QRcode.html`：本地离线二维码生成器
- `project_hub.py`：项目汇总桌面 GUI（PyQt5）
- `0.py`：以本地为蓝本同步到 GitHub 的命令行工具
- `1.png` ~ `7.png`、`dabeijing.png`：主页卡片背景与纹理
- `CUTY` `HDMI` `HTML` `MI*` `PPT*` `QR` `SHIP*`：作品封面 / 截图（无扩展名，按内容识别）
