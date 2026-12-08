# 股票轮动记录 · GitHub 自动更新

这是 `股票轮动记录_并行.py` 的 GitHub 移植版。每天 A 股收盘后自动运行脚本，从新浪财经拉取各股票缺失的行情数据，补充到 `轮动股票记录.xlsx`，并把更新后的文件推回仓库；同时通过 Bark 把运行结果推送到你的手机。

> 个人密钥（Bark Key）**不硬编码在代码里**，改用 GitHub Secret 注入，避免泄露。

## 文件结构

```
├── .github/workflows/stock-rotation.yml   # 定时任务（GitHub Actions）
├── stock_rotation.py                       # 移植后的主脚本
├── 轮动股票记录.xlsx                        # 数据文件（随仓库提交，每日回写）
├── requirements.txt                        # 依赖
├── .gitignore
└── README.md
```

## 与本地版的差异

| 项目 | 本地版 `股票轮动记录_并行.py` | 移植版 `stock_rotation.py` |
| --- | --- | --- |
| Excel 路径 | 硬编码 `Y:\A股票\轮动股票记录.xlsx` | 环境变量 `EXCEL_FILE`，默认脚本同目录 |
| Bark 密钥 | 硬编码 `BARK_KEY = 'KWYP4Wk6...'` | 环境变量 `BARK_KEY`（GitHub Secret 注入） |
| 其余逻辑 | — | 完全一致 |

## 部署步骤

### 1. 新建 GitHub 仓库

把本目录（`github_port/`）作为仓库根目录，创建仓库并推送：

```bash
cd github_port
git init
git add -A
git commit -m "init: 股票轮动记录 GitHub 移植版"
git branch -M main
git remote add origin https://github.com/<你的用户名>/<仓库名>.git
git push -u origin main
```

> 建议创建为 **Private（私有）仓库**，因为里面是你的自选股数据。

### 2. 配置 Secret（关键）

在 GitHub 仓库页面进入 **Settings → Secrets and variables → Actions → New repository secret**：

| Name | Value | 说明 |
| --- | --- | --- |
| `BARK_KEY` | 你原来的 Bark 推送密钥（本地脚本里 `BARK_KEY = '...'` 那一串） | 用于手机推送通知 |

点击 **Add secret** 保存。代码里通过 `${{ secrets.BARK_KEY }}` 读取，不会出现在仓库文件里。

### 3. 启用 Actions

推送后，GitHub 会自动识别 `.github/workflows/stock-rotation.yml`。

- **首次触发**：进入 **Actions** 页，选择 `股票轮动记录自动更新` 工作流，点 **Run workflow** 手动跑一次验证。
- **定时触发**：之后每个交易日（周一至周五）北京时间 **15:15** 自动运行。

## 定时规则说明

- 工作流使用 `cron: '15 7 * * 1-5'`，这是 **UTC 时间**。
- `07:15 UTC = 15:15 北京时间`，即 A 股收盘（15:00）后 15 分钟，保证当日行情已出。
- `1-5` 表示周一至周五。脚本内部会自动跳过周末（法定节假日会照常运行，但当天无新行情，脚本会自然“无新增记录”，不会出错）。

## 运行结果如何通知你

脚本通过 Bark 推送 4 种结果到手机：

- ✅ 正常完成
- ⚠️ 完成（含警告）
- ⚠️ 提前终止（K 线获取失败，但已保存已获取数据）
- ❌ 出错（Excel 占用 / 未捕获异常）

## 注意事项

1. **数据文件较大**：`轮动股票记录.xlsx` 约 24 MB（30 多万行）。每次运行都会把更新后的完整文件提交回仓库，仓库历史会随之增长。若在意体积，可考虑：
   - 定期 `git gc` 或历史清理；
   - 改用 Git LFS / 对象存储存放 Excel（需另行改造，脚本支持 `EXCEL_FILE` 环境变量指向任意路径）。
2. **节假日**：脚本只跳过周末，不含法定节假日判断；节假日运行不会报错，只是无新增数据。
3. **运行时长**：约 1700+ 只股票、并发 5 线程，加上随机延时，单次约 10 分钟，`timeout-minutes: 30` 足够。
4. **不要同时手动改本地文件**：仓库里的 Excel 会随每次运行更新，本地那份 `Y:\A股票\轮动股票记录.xlsx` 与仓库是两份独立副本，需自行决定是否回同步。
