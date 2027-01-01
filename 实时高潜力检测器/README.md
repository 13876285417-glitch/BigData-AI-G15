# 路线B｜高潜力实时检测器（Python 后端 + 网页）

> 解决两个问题：① 原来那份 `交互演示_高潜力初筛/index.html` 是**纯静态、模型系数内嵌在 JS 里**，双击就秒开、和 Python 没关系；
> ② 现在这份：网页只当界面，**每次检测都真调本机 Python**（`classifier.py` 的同一套模型），并**实时拉抖音同城公开 feed** 做「当下同城参照」。

## 启动（二选一）

- 双击本目录的 **`启动.command`**（会起服务并自动打开浏览器）
- 或终端：`python3 app.py` → 打开 `http://127.0.0.1:8765/`

> 依赖：Python 3 + pandas / scikit-learn / joblib / openpyxl / requests。
> 目录：脚本从上一级目录读 `高潜力初筛分类器/`（`classifier.py` + 两版 joblib）与 `路线B_同城真实生活UGC_补样后300条有效版.xlsx`——仓库根目录就是这种布局；本地「实践作业/」下也兼容 `../路线B_最终提交包/` 的布局。

## 一次检测发生了什么（真实链路，无假延时）

```
浏览器 (index.html)
  └─ POST /api/predict  {text, duration, hour, weekday, topic, which, cities}
       └─ Python app.py（按以下顺序真算）
            ├─ ① 实时拉同城公开 feed（api.amemv.com/aweme/v1/nearby/feed）
            │     多城市并发，≤4 城，单城 20 条，8s 超时；45s 缓存
            │     → 用训练集 180 条参照算同一套 S：同城「高潜力占比」+ 互动中位数
            ├─ ② 在同城实时文案里找相似：字符 2–4gram TF-IDF 余弦，取 Top 5
            ├─ ③ 模型常驻内存（全量 300 版 / 审计 180 版，joblib）
            │     TF-IDF 字符 2–4gram 特征化 → 上下文特征（时长 log / 小时 / 星期 / 题材）
            │     → LogisticRegression 打分 → σ，≥0.65 判高潜力
            └─ ④ 归因拆解（截距 + 文本块 + 上下文块 + 加减分项）
       返回 JSON：分数、判定、解释、每一步耗时、同城参照、调用日志
```

## 文件

| 文件 | 说明 |
|---|---|
| `app.py` | 本地服务（标准库 `ThreadingHTTPServer`），接口：`GET /`、`GET /api/meta`、`POST /api/predict`、`GET /api/feed` |
| `index.html` | 页面：输入 → 加载态 → 结果（分数/刻度条/解释/调用日志/同城参照） |
| `启动.command` | 双击启动 |

## 在 GitHub Pages 上打开会怎样

GitHub Pages 只能托管静态文件、跑不了 Python。线上 `docs/demo.html` 就是本目录的 `index.html`：它启动后会探测 `/api/meta`，
探测不到本机后端时，顶部出现黄色提示条、检测按钮置灰，并写明「下载仓库 → 本机 `python3 app.py` → http://127.0.0.1:8765/」。
想在线直接点着算分：用旧版离线演示 `docs/demo_offline.html`（模型系数内嵌在 JS 里）。

## 红线（与 MODEL_CARD 一致，页面里也写了）

- 分数**不是概率**，是排序用的分数；阈值 0.65 来自验证集；判 0 不等于不会火。
- 当前默认 `全量 300 版`：测试集 60 条已进训练 → **不得引用任何测试分数**；可引用的成绩只属于 `审计 180 版`（P=0.500、R=0.087、Macro-F1=0.450、PR-AUC=0.459）。
- **实时同城 feed 只作参照展示，不进模型、不重训**；模型和报告口径仍是原来的 300 条训练版（原始文件与 `reproduce_check.py` 未动）。
- 输入只用发布前可得信息：文案、时长、发布小时、星期、题材；点赞/评论/转发/收藏不入模。
