# 网页爬虫 Agent（雄安交易信息）

目标：
- 招标/资审公告近 7 天：项目名称、项目业主、招标代理机构、投资或合同额、投标文件递交截止时间
- 开标结果近 7 天：开标记录表、信用评价分值
- 中标候选人近 1 年：各投标单位投标报价、专家打分情况、被否决情况

输出为一个 Excel，包含 3 个 Sheet，每日自动更新。

## 目录
- `agent/main.py`：主程序
- `outputs/xaprtc_daily.xlsx`：输出文件
- `run.sh`：手动运行
- `run_daily.sh`：定时任务运行脚本
- `setup_launchd.sh`：安装 macOS 每天 08:00 自动运行

## 手动运行
```bash
cd /Users/clawbot/Projects/网页爬虫
source .venv/bin/activate
python agent/main.py --max-pages-7d 10 --max-pages-1y 25 --output outputs/xaprtc_daily.xlsx
```

## 每天早晨8点自动更新（macOS）
```bash
cd /Users/clawbot/Projects/网页爬虫
./setup_launchd.sh
```

启用后：
- 每天 08:00 自动执行 `run_daily.sh`
- 日志在 `logs/daily.log`、`logs/launchd.out.log`、`logs/launchd.err.log`

## 备注
- 目标站点部分分页在深页可能返回 500，程序已做容错并保留已抓数据。
- `--max-pages-1y` 越大，耗时越长。默认建议 25，兼顾覆盖度与稳定性。
