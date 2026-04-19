# Vessel Tracker

实时船舶信息查询工具，基于 VesselFinder 数据。

## 功能
- 输入船名（英文），批量查询实时 AIS 信息
- 获取目的港、ETA、导航状态、MMSI、IMO 等信息
- 实时流式显示查询进度和结果

## 本地运行

```bash
pip install -r requirements.txt
python vessel_app.py
```

访问 http://localhost:5001

## 部署到 Railway

1. 上传本项目到 GitHub
2. 登录 https://railway.app
3. New Project → Deploy from GitHub
4. 选择本仓库，自动部署完成
