# 暗流 · 末日避难所（Anliu: Doomsday Shelter）

> 面向线下大型阵营对抗剧本活动的本地 Web 化信息管理系统：玩家、主持人、管理员三端一体化，覆盖身份抽取、物资流通、PK / 俘虏、积分、交易、地图任务点与数据导出全流程。

一个从零设计并完整落地的自用项目：**单文件 Flask 后端 + 原生单页前端 + JSON 文件持久化**，无数据库、零构建、双击即用，已在 18 人规模的线下活动中实际运行。

---

## 1. 项目背景

「暗流 · 末日避难所」是一款线下多人阵营对抗剧本活动（末日避难所题材，含三分阵营、身份卡、物资交易、PK 与俘虏机制）。活动进行中，主持人与多个管理点（管理点 / 商人 / PK 角斗场 / 自由市场）需要实时核对玩家积分、金币、背包、PK 记录等大量信息，纸质台账完全无法支撑。

本项目把这些台账数字化，让一场 20 人级别的线下活动可以由 1 名主持人 + 2~3 名管理员流畅运转。

---

## 2. 项目亮点

| 亮点 | 说明 |
|---|---|
| **零依赖部署** | 不依赖数据库、前端构建工具或框架，`pip install flask` 后 `python app.py` 即可运行，活动现场可直接用笔记本开热点组网 |
| **单文件后端** | `app.py` 约 2200 行，内含全部 API 路由、数据模型、迁移逻辑、备份守护线程、Word 报告生成 |
| **单页前端** | `static/index.html` 约 1500 行原生 HTML/CSS/JS，三端（玩家 / 主持人 / 管理员）在同一页面按角色切换渲染，无刷新交互 |
| **JSON 持久化 + 自动迁移** | 全量数据存于 `data.json`，每次写操作自动落盘；`migrate()` 负责老数据补全字段，升级不丢数据；缺文件时按 `default_data()` 自动初始化 |
| **实时地图布点** | Leaflet + 校园底图 overlay，主持人点击地图即可创建任务点，各端共享 |
| **AI 战局分析** | 活动结束后把完整时间线交给 DeepSeek 生成 MVP 评选与剧情化复盘（未配置 Key 时自动降级为本地规则生成） |
| **报告与备份** | 一键导出 Word 活动总结（python-docx）、后台线程每 60 秒轮转备份 `data.json` |
| **公网可达** | 内置 cloudflared 隧道脚本，无公网 IP 也能把现场服务分享给远程参与者 |

---

## 3. 功能清单

| 模块 | 功能说明 |
|---|---|
| **三端入口** | 玩家（选名登录）、主持人（密码进入）、管理员（管理点 / 商人 / PK 角斗场 / 自由市场，各自独立密码） |
| **身份抽取** | 主持人初始化身份池，玩家自助随机抽取身份并查看剩余身份数 |
| **物资与市场** | 物资前缀 → 名称定义、市场价格表；商人买入按市价、卖出按市价 80%；管理点 / 主持人可单人发放或「一键全员发放」 |
| **物资可见性** | 主持人可按物资设置「所有人可见」或「仅持有者可见」，玩家端价目表按持有情况过滤 |
| **校园地图** | Leaflet + 底图 overlay，主持人点图创建任务点并持久化，各端可查看 |
| **PK / 监狱** | 主持人登记 PK（双方、方式、胜者、夺取物品）与俘虏（15 分钟倒计时入狱）；角斗场管理员录胜负并配置物资转移 |
| **玩家交易** | 发起方生成 4 位交易码 → 对方输入交易码加入 → 双方确认后物资互换；自由市场管理员可代双方执行 |
| **积分与阵营** | 三分阵营（破晓者 / 家园会 / 独狼），管理点录入积分，目标分与半场由主持人设定，排行榜实时更新 |
| **线索物资** | 把物资定义为「xx 线索」并挂载线索内容，仅持有该线索的玩家可查看（未持有返回 403） |
| **结束复盘** | 自动判定结果 + DeepSeek 生成战局分析 + Word 报告导出 |
| **数据管理** | 后台定时备份、清空日志 / 清空物资、重置游戏、导出 Word 备份 |

---

## 4. 技术栈

- **后端**：Python 3.9+ / Flask（单文件 `app.py`，无 ORM、无数据库，JSON 文件存储）
- **前端**：原生 HTML / CSS / JavaScript 单页应用（`static/index.html`），Leaflet 1.9.4 地图（CDN）
- **文档导出**：python-docx
- **AI 分析**：DeepSeek API（可选，通过环境变量注入 Key）
- **内网穿透**：cloudflared（`start_tunnel.py`）
- **进程启动**：`一键启动.bat` / `start_silent.vbs`（Windows 静默后台运行）

---

## 5. 目录结构

```
anliu-system/
├── app.py                  # 后端主程序：全部 API 路由 + 数据模型 + 备份线程 + 报告生成
├── static/
│   ├── index.html          # 单页前端（三端 UI + 全部交互逻辑）
│   └── campus_map.png      # 地图底图（Leaflet imageOverlay）
├── docs/
│   ├── 游戏设计方案.md      # 活动世界观与玩法设计
│   ├── 部署说明.md          # 局域网多人访问部署指南
│   └── README_原始版.md     # 早期版本说明（历史存档）
├── start_tunnel.py         # 一键启动 cloudflared 公网隧道并打印公网地址
├── start_silent.vbs        # 无窗口静默启动
├── 一键启动.bat             # Windows 一键启动（启服务 + 开浏览器 + 可选隧道）
├── .gitignore
└── README.md
```

运行后会额外生成：`data.json`（运行数据，已 gitignore）、`backups/`（自动备份）、`reports/`（Word 报告）、`temp/`（日志与临时文件）。

---

## 6. 快速开始

### 6.1 环境要求

- Python 3.9+（开发与实测环境 3.11）
- 可联网（Leaflet CDN；Word 导出需 python-docx；公网隧道需 cloudflared）

### 6.2 安装与启动

```bash
pip install flask python-docx requests
python app.py
```

启动后监听 `0.0.0.0:5000`：

- 本机：http://localhost:5000
- 局域网：`http://<本机IP>:5000`（手机、平板同 Wi-Fi 直接打开；Windows 用 `ipconfig` 查 IP）
- 首次运行会自动生成空数据 `data.json`，无需手工建库

Windows 用户也可直接双击 `一键启动.bat`（自动检测端口占用 → 启服务 → 打开浏览器 → 询问是否开公网隧道）。

### 6.3 公网访问（可选）

```bash
python start_tunnel.py
```

脚本会检测/启动 cloudflared，提取 `https://xxx.trycloudflare.com` 地址并复制到剪贴板。免费隧道地址每次重启都会变化，仅适合临时分享；长期稳定访问建议部署到带固定域名的平台。

---

## 7. 配置说明

### 7.1 角色密码

所有角色入口密码集中在 `static/index.html` 顶部的 `CONFIG` 对象中，部署前请自行修改：

```javascript
const CONFIG = Object.assign({
  HOST_PASSWORD: 'anliu-host-2026',        // 主持人入口密码
  MERCHANT_PASSWORD: 'anliu-shop-2026',    // 商人入口密码
  DEFAULT_PLAYER_PASSWORD: '1234'          // 玩家初始密码
}, window.ANLIU_CONFIG || {});
```

也可以在引入页面之前注入覆盖（`window.ANLIU_CONFIG = {...}`），避免改动源码。

### 7.2 AI 战局分析（可选）

```bash
# Windows
set DEEPSEEK_API_KEY=sk-xxxx
# Linux / macOS
export DEEPSEEK_API_KEY=sk-xxxx
```

未配置 Key 或网络不可达时，结束报告会自动降级为本地规则生成，其余功能不受影响。

### 7.3 安全边界（重要）

本项目面向**局域网 / 线下活动**场景设计：后端 API 未做独立鉴权，信任前端传入的角色身份；角色密码为前端校验。请不要直接暴露到不可信公网。若需公网部署，请在反向代理层增加 Basic Auth / IP 白名单，或自行在后端补齐鉴权中间件。

---

## 8. 数据文件（data.json）

运行数据随程序启动加载、每次操作落盘，主要结构：

| 字段 | 说明 |
|---|---|
| `players` | 玩家列表（id、name、faction、alive、password、backpack.gold / items、note） |
| `scores` | 积分流水（player_id、task、points、time） |
| `pks` / `captives` / `prison` | PK 记录、俘虏记录、监狱名单 |
| `settings` | 目标分、半场、管理点、角斗场、物资定义与市价、线索内容、物资可见性、开局任务 |
| `identity_pool` | 身份池（供玩家抽取） |
| `transactions` | 全量操作日志 |
| `trade_codes` | 玩家交易的 4 位交易码与挂起交易 |
| `map_points` | 地图任务点（name、lat、lng） |
| `seq` | 自增序列号 |

重置数据：主持人端「重置游戏」，或删除 `data.json` 后重启（自动按 `default_data()` 重建）。

---

## 9. FAQ

**启动报端口被占用**：`app.py` 固定 5000 端口。先看是否已有实例在跑；或 `netstat -ano | findstr :5000` 找到 PID 结束；也可改 `app.py` 末尾的 `port=5000`（同时调整 `start_tunnel.py` 中的本地地址）。

**隧道地址打不开**：免费 cloudflared 地址每次重启都变，重新运行 `start_tunnel.py` 获取新地址；本机需保持开机联网。

**地图白屏**：Leaflet 走 unpkg CDN，需联网。若要完全离线，可把 `index.html` 中两处 CDN 引用替换为本地文件。

**依赖缺失**：`pip install flask python-docx requests`；多 Python 环境时用 `python -m pip install ...` 确保装到运行 `app.py` 的解释器。

**误操作后恢复数据**：用 `backups/` 下最近一份 `backup_*.json` 覆盖 `data.json` 后重启。

---

## 10. 相关文档

- [docs/游戏设计方案.md](docs/游戏设计方案.md)：活动世界观、阵营与角色设定
- [docs/部署说明.md](docs/部署说明.md)：局域网多人访问部署指南
- [docs/README_原始版.md](docs/README_原始版.md)：早期 MVP 说明（历史存档）

---

## 11. License

[MIT](LICENSE)

---

> 本项目为社团自用工具开源而来，欢迎在此基础上继续扩展玩法模块（会议机制、紧急会议权、多场次存档等）。
