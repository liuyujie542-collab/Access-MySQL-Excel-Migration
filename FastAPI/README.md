# Tulip FastAPI 数据库访问网关（V4 最终版）

本目录是 Tulip 项目从 **Excel VBA + ODBC** 向 **Excel VBA + FastAPI + MySQL** 迁移的可行性验证最终交付物。V4 已冻结性能基线：

- 查询结果：**26,129 行 × 40 列 = 1,045,160 个数据值**
- 响应大小：**8.88 MiB**
- 端到端总耗时：**21.56 s（三次重复测试中位数）**
- 原 ODBC 版本参考耗时：20.30 s（FastAPI 额外增加约 1.26 s / 6.2%）
- 客户端不再需要安装 MySQL ODBC 驱动或配置 DSN

完整版本差异、代码改动与测试数据见 [FastAPI版本差异说明.md](FastAPI版本差异说明.md)。

## 目录

| 路径 | 说明 |
|---|---|
| [vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt](vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt) | DM 10NC 最终版 VBA 模块（V4 Optimized） |
| [vba/reference/V2/DMdownloadtenNC_FastAPI_English.txt](vba/reference/V2/DMdownloadtenNC_FastAPI_English.txt) | V2 初始性能检测版 VBA，用于版本对比 |
| [server/main.py](server/main.py) | FastAPI 应用入口、异常处理、性能中间件 |
| [server/api.py](server/api.py) | 健康检查、通用查询、通用存储过程、只读控制、类型序列化 |
| [server/database.py](server/database.py) | MySQL 连接池与连接生命周期管理 |
| [server/requirements.txt](server/requirements.txt) | Python 依赖锁定版本 |
| [server/.env.example](server/.env.example) | 环境变量示例（不含真实凭据） |

## 本地启动（Windows 可行性版本）

1. 进入 `server` 目录，将 `.env.example` 复制为 `.env`，填写实际的 MySQL 连接信息。`.env` 已被 `.gitignore` 排除，不应提交到仓库。
2. 安装依赖并启动服务：

   ```powershell
   python -m pip install -r requirements.txt
   python -m uvicorn main:app --host 127.0.0.1 --port 8001
   ```

3. 检查服务：

   ```text
   GET http://127.0.0.1:8001/api/health
   GET http://127.0.0.1:8001/api/database-health
   Swagger: http://127.0.0.1:8001/docs
   ```

## Excel VBA 接入

1. 备份原工作簿。
2. 打开原工作簿的 VBA 编辑器（`Alt+F11`），用 `vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt` 的完整内容替换原 `DMdownloadtenNC_English` 模块；不要同时保留两个同名的 `Download10NCbased`。
3. 默认 API 地址为 `http://127.0.0.1:8001`。若 FastAPI 部署在其他地址，修改模块顶部的 `API_BASE_URL`。
4. 原入口 `Download10NCbased`、筛选全局变量、工作表布局（第 5 行校验、D7:AQ 输出）、1,000 行分批写入均保持不变。

## 当前边界

- 本次交付为本地可行性验证版本，尚未包含正式部署所需的企业身份认证、HTTPS、Windows Service 封装、审计日志与完整数据保真验收。
- 版本差异证明的是行数、列数和端到端性能；数值、日期、前导零、中文及特殊字符、`NULL`/空字符串等字段级一致性仍需专项测试。
- 原工作簿中未修改 VBA 的业务语义；本目录中的 `server` 来自改造后的 FastAPI Gateway 最终版。
