# 用户管理服务 · 接口测试作品集

一套完整的接口测试交付物：**被测系统 + 测试用例 + Postman 自动化集合 + 缺陷单 + 测试报告 + 截图**。
用于求职作品集或接单时向客户展示「我能独立完成一个接口测试项目从 0 到交付」。

所有数据均为真实执行结果：28 条用例、16 通过、12 失败、10 条缺陷，任意时间重跑结果一致。

---

## 一、这个作品集展示了什么

| 能力 | 体现在哪 |
| --- | --- |
| 用例设计 | 28 条用例覆盖等价类、边界值、错误推测、状态迁移四种方法 |
| 工具使用 | Postman 集合 + 环境变量 + Tests 断言脚本 + 变量提取传递 |
| 缺陷管理 | 10 条缺陷含复现步骤、预期/实际、根因分析、修复建议、优先级 |
| 报告输出 | 结构化测试报告，有统计、有分类归因、有结论和回归建议 |
| 工程能力 | 用 FastAPI 自建被测服务，缺陷稳定可复现，不依赖外网 |

## 二、目录结构

```
api-test-portfolio/
├─ demo_api/                     被测系统（FastAPI）
│  ├─ main.py                    7 个接口，内置 3 条初始数据
│  └─ requirements.txt
├─ postman/
│  ├─ 用户管理服务.postman_collection.json   28 个请求 + 断言
│  └─ 本地环境.postman_environment.json      环境变量
├─ test-cases/
│  ├─ 接口测试用例表.xlsx         28 条用例 + 执行统计 sheet
│  └─ 接口测试用例表.csv          同内容，便于版本管理
├─ reports/
│  ├─ 缺陷单.xlsx                 10 条缺陷
│  ├─ 接口测试报告.md             测试报告正文
│  └─ newman运行报告.html         CLI 自动执行的可视化报告
├─ screenshots/
│  ├─ 接口文档.png                Swagger 自动生成文档
│  ├─ 用例表.png                  用例表总览
│  ├─ 缺陷单.png                  缺陷单总览
│  └─ newman运行报告.png          自动化执行结果
├─ gen_docs.py                   生成用例表/缺陷单 Excel 的脚本
├─ render_html.py                把表格渲染成 HTML 用于截图
└─ start_api.bat                 一键启动被测服务（Windows 双击）
```

## 三、怎么跑起来（3 步）

**第 1 步：启动被测服务**

双击 `start_api.bat`，或在命令行执行：

```bash
cd demo_api
D:\Python313\python.exe -m uvicorn main:app --host 127.0.0.1 --port 8000
```

看到 `Uvicorn running on http://127.0.0.1:8000` 即成功。浏览器打开 http://127.0.0.1:8000/docs 能看到接口文档。

**第 2 步：导入 Postman**

1. 打开 Postman → 左上角 `Import` → 拖入 `postman/用户管理服务.postman_collection.json`
2. 再 `Import` 一次 `postman/本地环境.postman_environment.json`
3. 右上角环境下拉框选择「本地环境」

**第 3 步：跑集合**

点集合名 → `Run` → `Run 用户管理服务 - 接口自动化测试`，在弹出的 Runner 里点 `Run`。

预期结果：**28 个请求、77 条断言，其中 24 条断言失败，涉及 12 个请求**。失败的 12 个请求正是缺陷单里的 10 条缺陷（有条缺陷对应多条用例）。

> 断言写的是「正确应该是什么样」，所以失败 = 发现了缺陷。这是接口测试的常规写法，不是脚本写错了。

**进阶：用命令行跑（可接 CI）**

Postman 的命令行版本 newman 可以脱离界面执行，适合每次代码提交后自动回归：

```bash
npm install -g newman newman-reporter-htmlextra
newman run postman/用户管理服务.postman_collection.json ^
       -e postman/本地环境.postman_environment.json ^
       -r htmlextra --reporter-htmlextra-export reports/newman运行报告.html
```

本仓库的 `reports/newman运行报告.html` 就是这样生成的，打开即可看到逐条断言明细（截图见 `screenshots/newman运行报告.png`）。

## 四、我的测试设计思路

**为什么自建被测服务**：外网公开 API 会改版、限流，缺陷无法长期复现；本地服务把缺陷固化下来，任何时候重跑都是同一批失败，答辩和复盘都站得住脚。

**7 个接口怎么覆盖**：一个典型的 CRUD 业务模块需要的接口，健康检查（探活）、列表查询（分页/搜索/过滤）、详情查询、创建、更新、删除、登录。数量不多但每条链路都有正例和反例。

**缺陷是怎么埋的**：不是乱写，而是模拟真实项目里最常见的几类问题——

1. 资源不存在时返回 200 而不是 404（查、改、删三条链路都有）；
2. 入参没有格式和边界校验（手机号、空用户名、枚举值、分页参数）；
3. 业务分支用异常控制流程（用户不存在就 `raise ValueError`，直接 500）。

这三类问题在真实项目里出现频率极高，写进报告里能体现「我不是只会点按钮，我知道问题为什么发生」。

## 五、给客户的交付清单（接单时怎么用）

接一个「接口测试」单，交付这 5 样基本够用：

1. 测试用例表（Excel，客户可直接改）
2. Postman 集合（客户可以自己重跑回归）
3. 缺陷单（开发直接照着修）
4. 测试报告（给项目经理看的结论）
5. 关键截图（放进周报或验收文档）

报价参考：按接口数量算，单接口 80–150 元，30 个接口以内的项目 3000–5000 元；纯用例设计不含执行可以打 6 折。

## 六、改造成你自己的项目（复用方法）

- 换被测系统：把 `demo_api/` 换成客户的接口地址，只改 Postman 集合里的 `baseUrl` 环境变量。
- 换用例：编辑 `gen_docs.py` 里的 `CASES` 和 `BUGS` 两个列表，重跑 `python gen_docs.py` 就生成新的 Excel。
- 换截图：`python render_html.py` 生成 HTML，用浏览器打开截图即可（比直接截 Excel 干净，不会被弹窗遮挡）。

## 七、常见问题

| 现象 | 原因 | 解决 |
| --- | --- | --- |
| 启动报 `ModuleNotFoundError: No module named 'fastapi'` | 依赖没装 | `D:\Python313\python.exe -m pip install fastapi uvicorn` |
| 启动报 `[Errno 10048] address already in use` | 8000 端口被占 | 换端口 `--port 8001`，同时把 Postman 环境里的 baseUrl 改掉 |
| pip 报 `Configuration file contains invalid cp936 characters` | 环境里有个错误的 pip 配置文件 | 先执行 `Remove-Item Env:PIP_CONFIG_FILE` 再装 |
| Postman 里所有请求都连不上 | 服务没启动，或环境没选 | 先确认 /docs 能打开，再检查右上角环境是否为「本地环境」 |
| 跑完发现某条用例结果和文档不一致 | 数据被前一条用例改过 | 重启服务复位数据后重跑（数据存内存，重启即恢复） |

## 八、技术栈

Python 3.13.17 · FastAPI 0.166.0 · Uvicorn 0.56.0 · Pydantic 2.14.4 · Postman · openpyxl
