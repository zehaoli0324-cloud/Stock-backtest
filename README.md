# 选股回测工具 StockBT V1

基于 akshare 的 A 股选股策略回测 Web 工具。支持手动输入、Excel 拖入、截图 OCR 识别股票代码，输出带中文股票名称的涨跌分析 Excel。

## 功能

- ✅ 三种输入方式：手动输入 / 拖入 Excel / 截图 OCR
- ✅ 自动识别股票中文名称
- ✅ 输出每日涨跌幅矩阵（红涨绿跌）
- ✅ 汇总涨跌家数、日均涨跌幅、区间累计
- ✅ 每只股票独立详情 Sheet
- ✅ 手机端适配

## 本地运行

```bash
# 安装依赖
pip install -r requirements.txt

# 运行
python app.py
# 访问 http://localhost:5000
```

## 部署到 Render（免费）

### 方式一：自动部署（推荐）

1. 将代码推送到 GitHub：
```bash
git init
git add .
git commit -m "first commit"
git branch -M main
git remote add origin https://github.com/你的用户名/stock-backtest-v1.git
git push -u origin main
```

2. 登录 [render.com](https://render.com) → New → Web Service
3. 连接你的 GitHub 仓库
4. Render 会自动读取 `render.yaml` 完成配置
5. 点击 **Deploy** → 等待部署完成（约 3-5 分钟）
6. 获得公开 URL，手机直接访问即可 ✅

### 方式二：手动配置 Render

| 项目 | 值 |
|------|-----|
| Environment | Python 3 |
| Build Command | `pip install -r requirements.txt` |
| Start Command | `gunicorn app:app --bind 0.0.0.0:$PORT --timeout 120 --workers 2` |

## API 接口

| 路由 | 方法 | 说明 |
|------|------|------|
| `GET /` | GET | 主页面 |
| `/api/parse-codes` | POST | 解析文件/文本中的股票代码 |
| `/api/backtest` | POST | 执行回测，返回 Excel |
| `/api/stock-name/<code>` | GET | 查询股票中文名 |

## 注意事项

- OCR 截图识别需要在服务器安装 `tesseract-ocr`：
  ```bash
  # Ubuntu/Debian
  sudo apt-get install tesseract-ocr tesseract-ocr-chi-sim
  ```
  Render 免费版不支持系统包安装，截图识别功能建议本地使用。
- 数据来源：东方财富（通过 akshare）
- Render 免费版有冷启动时间（约 30-60 秒），首次访问请稍候
