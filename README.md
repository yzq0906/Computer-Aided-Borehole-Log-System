# 钻孔柱状图计算机辅助成图系统

基于 MapGIS 6.x 的钻孔柱状图计算机辅助成图软件。读入钻孔数据工作表（.xls / .xlsx），自动生成柱状图成果：点文件 `.WT`、线文件 `.WL`、区文件 `.WP` 及工程文件 `.MPJ`。纯 Python 读写 MapGIS 二进制格式，不依赖 MapGIS 安装或 COM 组件。

## 功能

- 导入钻孔数据：孔口座标、回次进尺、岩矿心长、采取率、分层、岩性描述、采样与分析、钻孔结构、弯曲度测量、孔深检查、图签
- 图面实时预览与放大/缩小/全图显示
- 生成柱状图（MapGIS `.WT/.WL/.WP/.MPJ`），图面版式以 ZK502/ZK503 成品图为基准
- 提取标准数据表（唯一可导入的内置模板，含隐藏标识）
- 自定义表头：改了数据表列名后，用【工具 → 自定义表头】填入新列名即可按新名称识别（默认名称始终有效）
- 导入后自动检查数据一致性（回次衔接、分层、采取率、样品/结构深度等）
- 启动时自动检查版本；菜单支持在线检查并自动下载安装更新
- 启动即进入钻孔柱状图工作区，不设功能导航主页
- 水文柱状图功能区：通过【工具 → 水文柱状图】打开独立窗口；分层、RQD、力学样录入，支持 DXF、MAPGIS、PDF、PNG 输出；窗口图标和任务栏标识与钻孔功能区一致
- 高 DPI 感知：Per-Monitor Awareness V2 + 窗口级 DPI 缩放，高分屏/多显示器下文字清晰
- 帮助菜单：【操作说明】简要流程、【作者信息】作者与微信、【软件更新】、【关于】；水文柱状图窗口不再提供帮助入口
- exe 右键属性 → 详细信息可见作者（杨了个羊）、版本（2.8.0.0）、产品名与微信备注

## 运行

已打包程序：见桌面交付目录的 `钻孔柱状图计算机辅助成图系统.exe`。

源码运行（需 Python 3.13）：

```bash
pip install xlrd openpyxl pillow ezdxf
python main.py
```

## 打包

```bash
python -m PyInstaller 岩柱智绘.spec --noconfirm
```

## 目录结构

- `main.py`：程序入口
- `borecol/`：核心模块（成图、MapGIS 读写、Excel 解析、渲染、界面）
- `hydrocol/`：水文柱状图功能区源码（独立流程，未改动核心逻辑）
- `template/`：标准数据表模板
- `assets/`：图标
- `使用说明.md`：用户手册

## 仓库与更新

- 仓库地址：https://github.com/yzq0906/Computer-Aided-Borehole-Log-System
- 主分支：`master`

后续更新源码后，推送到 GitHub：

```bash
git add .
git commit -m "说明本次修改"
git push -u origin master
```

## 作者

杨了个羊　微信：YZQ09061219

## 版本

v2.8

## 自动更新发布说明（维护者）

`borecol/updater.py` 通过 `version.json`（仓库根目录）检查版本，依次回退 GitHub raw、GitHub API、gh-proxy、jsDelivr、Gcore jsDelivr。发布新版步骤：
1. 更新 `borecol/updater.py` 中 `CURRENT_VERSION`；
2. 打包 exe，复制到 `releases/BoreholeLogSystem.exe`，并拆分分卷；**分卷文件名必须带版本号**（如 `releases/BoreholeLogSystem_v2.8.exe.1` / `.2` / `.3`），避免 CDN/代理按旧文件名缓存导致下载到旧版本（每份小于 20MB）；
3. 更新仓库根目录 `version.json` 的 `version` / `date` / `notes` / `parts` / `sha256`（整包 SHA-256）；
4. `git add -f releases/...` 提交并推送。客户端启动或点【软件更新】即可自动下载、合并、校验并安装。
