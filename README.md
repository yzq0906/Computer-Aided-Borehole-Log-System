# 钻孔柱状图计算机辅助成图系统

基于 MapGIS 6.x 的钻孔柱状图计算机辅助成图软件。读入钻孔数据工作表（.xls / .xlsx），自动生成柱状图成果：点文件 `.WT`、线文件 `.WL`、区文件 `.WP` 及工程文件 `.MPJ`。纯 Python 读写 MapGIS 二进制格式，不依赖 MapGIS 安装或 COM 组件。

## 功能

- 导入钻孔数据：孔口座标、回次进尺、岩矿心长、采取率、分层、岩性描述、采样与分析、钻孔结构、弯曲度测量、孔深检查、图签
- 图面实时预览与放大/缩小/全图显示
- 生成柱状图（MapGIS `.WT/.WL/.WP/.MPJ`），图面版式以 ZK502/ZK503 成品图为基准
- 提取标准数据表

## 运行

已打包程序：见桌面交付目录的 `钻孔柱状图计算机辅助成图系统.exe`。

源码运行（需 Python 3.13）：

```bash
pip install xlrd openpyxl pillow
python main.py
```

## 打包

```bash
python -m PyInstaller 岩柱智绘.spec --noconfirm
```

## 目录结构

- `main.py`：程序入口
- `borecol/`：核心模块（成图、MapGIS 读写、Excel 解析、渲染、界面）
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

## 版本

v2.1
