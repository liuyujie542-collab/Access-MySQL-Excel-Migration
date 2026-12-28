# Tulip FastAPI 版本差异说明（V2 → V4）

> 适用范围：只记录 **V2 初始性能检测版 → V3 UTF-8 优化版 → V4 JSON Parser 优化版（最终版）** 之间的代码与性能差异，不重复接口设计、部署步骤和完整开发记录。
>
> 代码核对日期：2026-12-28

## 1. 版本与文件对照

| 版本 | 定位 | 代码位置 | 保存状态 |
|---|---|---|---|
| 初版（历史参考） | 首个跑通 HTTP 链路的版本，仅有端到端耗时，26,129 行、40 列、总耗时 44.38 s | 无独立版本文件 | 不作为 V2–V4 的同口径对比基线 |
| V2 初始检测版 | 带分项计时的性能基线：HTTP、响应体、UTF-8 Decode、JSON Parse、数组转换、Excel 写入等 | [性能包中的 VBA](<vba/reference/V2/DMdownloadtenNC_FastAPI_English.txt>) | 已保留 |
| V3 UTF-8 优化版 | 用 `http.responseText` 替代 `Utf8Text(responseBytes)` | 未单独保存中间文件；改动已包含在最终版中 | 以 V2 与 V4 的差异为准 |
| V4 JSON Parser 优化版（最终版） | `JsonParseString` 增加无转义字符串的快路径 | [最终 VBA 模块](vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt) | 当前最终版 |

说明：

- 当前仓库只保留 **V2 基线** 与 **V4 最终版**，V3 是两次提交之间的中间状态，没有单独的 `V3` 文件。
- 相对于 V2，最终版的代码差异只有两组：`HttpPostJson` 的响应文本获取（V3），以及 `JsonParseString` 的解析实现（V4）。
- V2 与 V4 的 Python 文件 `api.py`、`main.py`、`database.py` 内容一致；**V3、V4 均为 VBA 客户端优化，没有修改 FastAPI 服务端实现、API 契约或数据库对象。**

## 2. 版本差异总览

| 对比项 | V2 初始检测版 | V3 UTF-8 优化版 | V4 JSON Parser 优化版 |
|---|---|---|---|
| 响应文本获取 | `responseBody` → `Utf8Text(responseBytes)` | `http.responseText` | 同 V3 |
| 响应体大小统计 | 保留 `responseBytes`，计算 Response MiB | 同 V2 | 同 V2 |
| JSON 字符串解析 | 全部字符串逐字符扫描、逐字符拼接 | 同 V2 | 无转义字符串走快路径；含转义字符串走原慢路径 |
| Python 服务端 | 基线 | 无变化 | 无变化 |
| SQL、过滤条件、字段顺序、1000 行分批、Excel 布局 | 基线 | 无变化 | 无变化 |
| 行数 × 列数 | 26,129 × 40 | 26,129 × 40 | 26,129 × 40 |
| 总耗时 | 38.02 s | 26.13 s | **21.56 s（三次中位数）** |

## 3. V2 → V3：UTF-8 解码优化

### 3.1 问题

V2 的 `HttpPostJson` 已经通过 `http.responseBody` 取得了完整响应字节，用于统计响应大小（8.88 MiB）。随后为了得到可解析的 JSON 文本，又调用 `Utf8Text(responseBytes)`：

- 将整个响应字节数组写入 `ADODB.Stream`；
- 再以 UTF-8 文本模式读回；
- 相当于对约 8.88 MiB 响应做一次完整的字节 → 文本转换。

该步骤在 V2 中耗时 **10.23 s**，是除 Excel 写入之外最大的客户端开销。

### 3.2 代码差异

V2 位置：[性能包 VBA 第 180–216 行](<vba/reference/V2/DMdownloadtenNC_FastAPI_English.txt#L180-L216>)，原逻辑：

```vb
If available Then responseText = Utf8Text(responseBytes)
If Len(responseText) = 0 Then responseText = http.responseText
```

V3 及最终版位置：[最终 VBA 第 180–216 行](vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt#L180-L216)，改为：

```vb
If available Then responseText = http.responseText
If Len(responseText) = 0 Then responseText = http.responseText
```

同时保留以下内容不变：

- 仍然读取 `responseBytes = http.responseBody`，仅用于 `perfBytes` / `Response MiB` 统计。
- 仍保留 `Len(responseText) = 0` 时的 `http.responseText` 兜底。
- 服务端请求头、超时、HTTP 状态处理、错误码与 JSON 解析入口均未变化。
- `Utf8Bytes`、`Utf8Text` 两个辅助函数仍保留在模块中，但不再参与最终版的请求/响应主链路。

### 3.3 V2 → V3 性能变化

| 指标 | V2 | V3 | 变化 |
|---|---:|---:|---:|
| UTF-8 Decode | 10.23 s | 0.02 s | **减少 10.21 s，约 -99.8%** |
| JSON Parse | 5.11 s | 5.16 s | +0.05 s（未优化该模块，视为运行波动） |
| Excel Bulk Write | 20.21 s | 18.43 s | -1.78 s（Excel 写入波动，不能归因于 UTF-8 优化） |
| 总耗时 | 38.02 s | 26.13 s | **减少 11.89 s，约 -31.3%** |

结论：V3 的主要收益来自取消重复的整包 UTF-8 文本解码，直接复用 MSXML 原生 `responseText`。V3 测试仍输出 26,129 行、40 列；字符与数据类型保真需按后续数据验证项继续核对。

## 4. V3 → V4：JSON Parser 优化

### 4.1 问题

V2/V3 的 `JsonParseString` 对每个 JSON 字符串都执行：

```vb
ch = Mid$(mJson, mPos, 1)
...
out = out & ch
mPos = mPos + 1
```

对于不含任何转义字符的普通字符串，仍需要逐字符读取并反复拼接，产生大量临时字符串。而本接口返回的 40 个字段名和 1,045,160 个数据值中，大部分字符串都不包含转义序列。

### 4.2 代码差异

最终版位置：[最终 VBA 第 254–426 行](vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt#L254-L426)。V2 原实现位于 [性能包 VBA 第 254–307 行](<vba/reference/V2/DMdownloadtenNC_FastAPI_English.txt#L254-L307>)。

V4 将 `JsonParseString` 拆成 Fast Path / Slow Path：

**快路径（字符串中无 `\`）**

1. 用 `InStr(..., vbBinaryCompare)` 查找当前字符串的结束双引号；
2. 用一次 `Mid$` 取出整个字符串片段；
3. 用 `InStr` 判断片段中是否存在反斜杠；
4. 若无反斜杠，仍逐字符检查非法控制字符（`code >= 0 And code < 32`）；
5. 直接返回整个片段并一次性推进 `mPos`。

**慢路径（字符串包含转义或其他需要逐字符处理的片段）**

当片段中出现反斜杠，或快路径遇到异常结束引号时，仍走原有逐字符逻辑，保留以下转义处理：

```text
\"   \\   \/   \b   \f   \n   \r   \t   \uXXXX
```

`\uXXXX` 仍执行 4 位十六进制校验，再通过 `CLng("&H" & hex)` 与 `ChrW$` 还原字符。控制字符检查、未结束字符串检查、转义不完整检查仍保留。唯一可见的诊断文本微调：不支持转义序列时统一报 `Unsupported escape sequence.`（原消息附带具体转义字符）。

### 4.3 V3 → V4 性能变化

| 指标 | V3 | V4（三次中位数） | 变化 |
|---|---:|---:|---:|
| JSON Parse | 5.16 s | 3.85 s | **减少 1.31 s，约 -25.4%** |
| UTF-8 Decode | 0.02 s | 0.02 s | 无变化 |
| Excel Bulk Write | 18.43 s | 15.32 s | -3.11 s（写入波动，不能全部归因于 JSON Parser） |
| 总耗时 | 26.13 s | 21.56 s | 减少 4.57 s，约 -17.5% |

按 V2 → V4 的统一口径，JSON Parse 从 5.11 s 降至 3.85 s，减少 1.26 s，约 **-24.7%**。

需要注意：V3 → V4 总耗时的下降中，只有 JSON Parse 的 **1.31 s / -25.4%** 可以直接对应到本次解析器代码改动；Excel Bulk Write 的下降属于客户端波动，不能算作 JSON Parser 优化的收益。

## 5. V4 性能基线（三次重复测试）

测试条件：

- 查询结果：**26,129 行 × 40 列 = 1,045,160 个数据值**；
- 响应大小：**8.88 MiB**；
- 三次测试均成功输出完整 26,129 行；
- 以下耗时单位均为秒（s）。

| 指标 | 第一次 | 第二次 | 第三次 | 平均值 | 中位数 |
|---|---:|---:|---:|---:|---:|
| HTTP Send | 1.08 | 1.30 | 1.14 | 1.17 | 1.14 |
| Response Body | 0.01 | 0.01 | 0.00 | 0.01 | 0.01 |
| UTF-8 Decode | 0.02 | 0.02 | 0.02 | 0.02 | 0.02 |
| JSON Parse | 3.87 | 3.64 | 3.85 | 3.79 | 3.85 |
| Array Transformation | 0.42 | 0.41 | 0.43 | 0.42 | 0.42 |
| Excel Bulk Write | 18.98 | 15.20 | 15.32 | 16.50 | 15.32 |
| Progress | 0.07 | 0.08 | 0.10 | 0.08 | 0.08 |
| NumberFormat | 0.01 | 0.01 | 0.01 | 0.01 | 0.01 |
| **总耗时** | **25.09** | **21.30** | **21.56** | **22.65** | **21.56** |

### 5.1 波动归因

第一次 25.09 s，后两次 21.30 s / 21.56 s，主要差异集中在 Excel Bulk Write：

- Excel Bulk Write 三次为 18.98 s、15.20 s、15.32 s，最大差 **3.78 s**；
- HTTP Send 最大差 0.22 s；
- JSON Parse 最大差 0.23 s；
- UTF-8 Decode 无变化；
- Array Transformation 最大差 0.02 s。

因此，FastAPI 请求/响应与客户端解析部分相对稳定，主要波动来自 Excel 工作表写入阶段。可能是 Excel 内部缓存、工作簿状态、内存管理或操作系统调度等因素，但当前没有足够证据确定具体原因。**不能据此判断 FastAPI 服务端性能不稳定。**

### 5.2 最终版相对原始 ODBC 版本

| 架构 | 总耗时 |
|---|---:|
| 原 ODBC 版本 | 20.30 s |
| FastAPI V4 最终版（中位数） | 21.56 s |

- FastAPI 额外耗时：**1.26 s**；
- 相对 ODBC 增加约 **6.2%**；
- 相比最早跑通版的 44.38 s，最终版中位数 21.56 s，减少 22.82 s，约 **-51.4%**。

以最终版第三次测试为例，耗时分布为：Excel Bulk Write 15.32 s（71.06%）、JSON Parse 3.85 s（17.86%）、HTTP Send 1.14 s（5.29%）、Array Transformation 0.43 s（1.99%）、UTF-8 Decode 0.02 s（0.09%）、其他开销合计约 0.80 s（3.71%）。

## 6. 未发生变化的边界

为避免版本差异被误解为架构重写，以下部分在 V2 → V4 之间保持不变：

### 6.1 FastAPI 服务端

- [api.py](server/api.py)：接口 `/api/health`、`/api/database-health`、`/api/query`、`/api/procedure`，只读事务执行、参数占位符适配、存储过程白名单、字段元数据与行数据返回、数据库耗时日志，均与 V2 相同。
- [main.py](server/main.py)：FastAPI 应用、性能中间件（`X-Server-Processing-Ms`）、异常处理，均与 V2 相同。
- [database.py](server/database.py)：连接池、连接获取/归还及性能日志，均与 V2 相同。
- 没有修改数据库表、View、Stored Procedure，也没有修改 `.env` 或依赖版本。

### 6.2 VBA 业务与数据链路

- `BuildQuery`、`BuildRequestBody`、参数转义、qmark 风格请求体、HTTP 超时配置：未变。
- 查询字段数量与顺序、工作表中 D7:AQ 的列映射、行 5 字段校验：未变。
- 1,000 行分批、`SheetValues` 的数据保护规则、将数据写入工作表的方式：未变。
- 7 阶段进度提示、耗时汇总、异常处理与错误码：未变，仅新增了分项耗时输出（V2 起已有）。
- `API_BASE_URL` 仍由 VBA 中的常量配置，最终版使用 `http://127.0.0.1:8001`。

## 7. 最终版状态与验证边界

- **性能基线冻结在 V4**：以三次测试中位数 **21.56 s** 作为当前参考值；不继续优化 Excel Bulk Write、Python JSON 序列化、Gzip、CSV、NDJSON 等方向。
- 目前能直接证明的是：V4 完整输出 26,129 行、40 列，共 1,045,160 个数据值，响应 8.88 MiB，端到端耗时达到上述水平。
- 行数与列数正确**不等于所有字段内容完全一致**。以下内容仍需在数据保真验证阶段逐项核对：数值类型、日期类型、10NC 物料编码、前导零、中文及特殊字符、`NULL` 与空字符串、全部字段内容。
- V3/V4 未修改服务端 JSON 序列化规则与 VBA 工作表写入路径；若后续发现数据保真问题，应作为新问题单独修复并记录，不归入本次纯性能版本差异。
- 本次发布已将最终 VBA 模块命名为 [DMdownloadtenNC_FastAPI_V4_Optimized.txt](vba/DMdownloadtenNC_FastAPI_V4_Optimized.txt)；它与本地开发文件 `DMdownloadtenNC_FastAPI_English.txt` 内容一致，均对应 V4 最终版。
