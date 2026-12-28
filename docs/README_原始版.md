---
AIGC:
    Label: "1"
    ContentProducer: 001191440300708461136T1XGW3
    ProduceID: 50beb1f4be351fc74faeb60a86880b21_291bf466918c11f18e22525400f8a581
    ReservedCode1: 6THjAsCPrLIHlx18Hl2zqmHEMEUPOQsn0nBo2l0BCYvbAW6vad51HLveZey+W8/iFva2+CCPxniVXw1NNGuye7eSWHMHYYhUqpC8X/4HR1oCqF98LdJOWpxza5eaawvMJyo1VUw2fVFLdKmJqum1DAOZdx0FdCaujkIaiTySvOJsyEbah3Zm3oocJf4=
    ContentPropagator: 001191440300708461136T1XGW3
    PropagateID: 50beb1f4be351fc74faeb60a86880b21_291bf466918c11f18e22525400f8a581
    ReservedCode2: 6THjAsCPrLIHlx18Hl2zqmHEMEUPOQsn0nBo2l0BCYvbAW6vad51HLveZey+W8/iFva2+CCPxniVXw1NNGuye7eSWHMHYYhUqpC8X/4HR1oCqF98LdJOWpxza5eaawvMJyo1VUw2fVFLdKmJqum1DAOZdx0FdCaujkIaiTySvOJsyEbah3Zm3oocJf4=
---

# 暗流 · 活动信息核对系统 (MVP)

针对《暗流》推理社团活动开发的信息核对工具：身份管理 + 积分实时统计 + PK/俘虏登记。

## 功能

| 端 | 功能 |
|---|---|
| 主持人端 | 批量添加玩家/分配阵营、录入积分（加减分）、登记 PK（方式/胜者/夺取物品）、俘虏登记（15分钟倒计时/释放）、积分看板（好人总分目标进度条、中立私利排名） |
| 玩家端 | 选择自己的名字后查看：身份、积分、存活/俘虏状态、全体积分排行 |

## 运行方法

### 1. 安装 Python（如未安装）
官网下载安装：https://www.python.org/downloads/ （安装时勾选 Add to PATH）

### 2. 安装依赖（只需一次）
打开命令提示符（Win+R 输入 cmd），执行：
```
pip install flask
```

### 3. 启动服务
进入本文件夹，执行：
```
python app.py
```
看到 `Running on http://0.0.0.0:5000` 即启动成功。

### 4. 访问
- **主持人**（电脑上）：浏览器打开 http://127.0.0.1:5000
- **玩家**（手机上）：需与电脑连同一个 WiFi，浏览器打开 http://<电脑IP>:5000
  - 查看电脑IP：命令行执行 `ipconfig`，找「无线局域网适配器」下的 IPv4 地址（形如 192.168.x.x）

### 5. 停止
在运行 app.py 的窗口按 `Ctrl+C`。

## 使用流程建议

1. 开局：主持人端「玩家管理」批量粘贴玩家名单（每行 `名字` 或 `名字,阵营`）→ 点批量添加
2. 设置好人目标分（如 200）、确认半场
3. 活动进行中：任务点完成 → 「积分录入」选玩家+任务+分值提交；PK 发生 → 「PK/俘虏」登记；俘虏 → 登记后自动 15 分钟倒计时，到期或释放时点「释放」
4. 中场/结算：看板页展示好人总分进度条、中立私利排名，可投影或分享屏幕

## 数据说明

- 所有数据保存在同目录 `data.json`，重启服务不丢失
- 「活动设置」里可切换上半场/下半场，积分记录会自动标注场次
- 「重置」清空数据：删除 `data.json` 文件后重启服务即可

## 技术栈

- 后端：Python + Flask（单文件 app.py）
- 前端：原生 HTML/JS，移动端适配，3 秒自动刷新
- 存储：JSON 文件持久化，无需数据库
*（内容由AI生成，仅供参考）*
