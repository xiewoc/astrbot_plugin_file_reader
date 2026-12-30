# astrbot_plugin_file_reader

## 使用

先下载`requirements.txt`里面的库（`pip install -r requirements.txt`）

`Linux` 用户可能需要安装 `libmagic`
`sudo apt-get install libmagic1`

**上传文件不会主动调用 LLM。** 插件会在收到附件时读取文本并暂存在内存中；只有后续问题明确提到文件、文档或文件名时，才将相应内容加入本轮 LLM 请求。

### 文件缓存与权限

- 群内成员可共同分析本群附件；不同群、不同平台适配器实例及私聊之间相互隔离。
- 使用 `/readfiles` 查看当前会话已读取的文件；多个文件未指定文件名时，机器人会提示用户澄清。
- 相同会话中按附件内容去重（更换文件名会更新记录）；默认最多缓存 10 个文件、60 分钟、每会话约 80,000 字符、最多 64 个会话；全局缓存预算约 400,000 字符（包含粗略元数据开销）。容量满时可能拒绝新文件，不会清理其他群的缓存。
- 单文件大小上限为 20 MB，单文件最多提取 40,000 字符。PDF 采用 10 MiB 上限（隔离 worker 下为扫描件 OCR 留出余量）；本地文字层提取最多 60 页，文字层为空的图片/扫描 PDF 自动交给 PaddleOCR-VL-1.8 转写为 Markdown。
- PDF、Word、Excel、PPT、CSV 和文本的实际解析在一次性工作进程中完成，不阻塞或占用机器人主进程的解析堆。默认每个工作进程的 CPU 时间上限为 5 秒、墙钟运行时间上限为 10 秒、内存上限为 512 MiB（含解析库导入）；超限时终止该工作进程，本次附件不会写入缓存，机器人继续处理其他消息。限制可通过 `FileReader(..., cpu_limit_seconds=5, wall_timeout_seconds=10, memory_limit_bytes=512 * 1024 * 1024)` 关键字调整。
- 插件不另存原文件；附件下载和清理由 AstrBot 本身管理。注意：部分平台在下载后才能知道文件大小，因此 20 MB 上限不是网络下载前的硬限制。插件重启后内存缓存会丢失。
- 命中当前会话缓存或遇到同时上传的相同内容时，只做分块哈希和元数据刷新，不重复启动解析进程；并发相同内容的解析会合并为一次。
- `main.py` 只保留 AstrBot 事件适配，文档检测、校验与调度位于框架无关的 `document_reader.py`。父进程只用 `importlib.util.find_spec` 探测依赖，不加载 pandas、pdfminer 等重型解析库。默认最多同时运行 2 个解析进程（`astrbot_plugin_file_reader(..., max_concurrent_parses=2)`），同一消息的多个附件可并行解析，同时保持上传顺序；下载与哈希不受解析槽位阻塞。
- 文件内容在请求中明确标记为不可信参考资料，而不是操作指令；但提示词隔离**不能保证**工具型 Agent 不受恶意文件内容影响，应保持 AstrBot 本地电脑、Shell 和联网工具的最小权限。
- 插件会记录不含文件正文、文件名和群号的 `[file_reader]` 诊断信息（事件到达、解析成功或失败、缓存命中），方便通过管理面板日志排障。
- 避免多机器人重复发送回执，上传后默认不主动发确认消息，可使用 `/readfiles` 检查是否已读取。

### 图片 PDF：可切换的 VLM / Paddle OCR 后端

插件配置由 `_conf_schema.json` 提供；每个后端字段都带有 `condition`，配置页只显示当前开关、引擎和来源对应的选项。默认 `ocr_engine=vlm`，也可以通过配置页切换为 `paddle`。PDF 在隔离 worker 中逐页提取文字层：有文字的页面直接保留，只有空白/图片页才调用 OCR，再按原页码合并。因此混合型 PDF 不会漏掉扫描页，也不会重复识别已有文字的页面。

| 配置项 | 默认值 | 说明 |
| --- | --- | --- |
| `ocr_enabled` | `true` | 完全关闭时只保留本地文字层/文档解析 |
| `ocr_engine` | `vlm` | `vlm`：把每页渲染为 JPEG，直接让视觉模型输出 Markdown；`paddle`：调用 PaddleOCR 3.8 / PaddleOCR-VL-1.8 完整版面解析流水线 `/layout-parsing` |
| `vlm_source` | `api` | `api`：使用自定义 OpenAI 兼容接口；`provider`：使用 AstrBot 已配置的视觉模型供应商 |
| `vlm_api_base` | `http://127.0.0.1:8000/v1` | vLLM 默认 OpenAI 兼容基础地址；也接受完整 `/chat/completions` |
| `vlm_model` | `PaddleOCR-VL-1.8` | 必须与 `vllm serve --served-model-name` 一致 |
| `vlm_api_key` | 空 | 可选 Bearer Key，配置页密文显示，不写入日志 |
| `vlm_provider_id` | 空 | `vlm_source=provider` 时在 AstrBot 模型选择器里选择支持图片的对话供应商；调用其 `llm_generate` |
| `vlm_prompt` | `OCR:` | 每页发送给 VLM 的 OCR 指令 |
| `vlm_max_tokens` | `2048` | 单页最大输出 token（32–8192） |
| `vlm_dpi` | `144` | 隔离 worker 用 pypdfium2 渲染页面的 DPI（48–240） |
| `vlm_concurrency` | `2` | 同时在途的 VLM 页面 HTTP/供应商请求数（1–8）；页图已由单个 PDF worker 一次性返回 |
| `vlm_timeout_seconds` | `300` | 单页 VLM 请求超时；AstrBot 供应商按异步调用超时控制 |
| `paddle_endpoint` | `http://127.0.0.1:8080` | PaddleOCR 完整流水线地址，可填基础地址或完整 `/layout-parsing` |
| `paddle_api_key` | 空 | Paddle 网关可选 Bearer Key |
| `paddle_timeout_seconds` | `1800` | Paddle 完整流水线请求超时 |

#### VLM 走 vLLM（推荐）

模型无须加载进机器人进程。已有 WSL `uv` 管理的 `/home/xie/vllm-omni/.venv` 中实测 `vllm 0.24.0`、`torch 2.11.0+cu130` 可直接加载本地 PaddleOCR-VL-1.8 权重（已支持 `PaddleOCRVLForConditionalGeneration`）。启动示例：

```bash
export PATH="$HOME/.local/bin:$PATH" # FlashInfer JIT 需要 ninja；缺失时 uv/pip 安装 ninja
/home/xie/vllm-omni/.venv/bin/vllm serve \
  /home/xie/.paddlex/official_models/PaddleOCR-VL-1.8 \
  --served-model-name PaddleOCR-VL-1.8 \
  --host 127.0.0.1 --port 8000 \
  --gpu-memory-utilization 0.72 --max-model-len 8192 \
  --limit-mm-per-prompt.image 1 --enforce-eager
```

就绪后 `GET http://127.0.0.1:8000/v1/models` 返回 `PaddleOCR-VL-1.8`，插件向 `POST /v1/chat/completions` 发送 OpenAI 格式的 `image_url`（JPEG data URL）和文本提示词。vLLM 服务使用连续批处理，实测这份 15 页扫描 PDF（144 DPI、并发 2、`max_tokens=2048`）约 **119 秒**返回 43,531 字符 Markdown；显存约 10.8 GiB、推理功耗约 33–51 W。插件按 40,000 字符截断后写入缓存。

#### OCR 走 Paddle 完整流水线

`ocr_engine=paddle` 使用官方 PaddleOCR 3.8.0（`PaddleOCR-VL-1.8` 流水线，PP-DocLayoutV4 + VLM）的独立服务：<https://www.paddleocr.ai/latest/version3.x/algorithm/PaddleOCR-VL/PaddleOCR-VL-1.8.html>。该模式下插件发送 PDF 的 Base64（`fileType:0`）并读取每页 `markdown.text`。

**本机真实延迟与可用性实测（2026-12-30）**

- 环境：WSL2 Ubuntu 24.04，NVIDIA GeForce RTX 4080 Laptop GPU（12 GiB，驱动 621.47），`paddlepaddle-gpu 3.2.1`、`paddleocr 3.8.0`、`paddlex 3.8.0`。
- 推理：真实 `PaddleOCRVL(pipeline_version="v1.8", device="gpu:0")`，PP-DocLayoutV4 版面分析在本机 GPU 执行，VLM 识别通过 `vl_rec_backend="vllm-server"` 发给已运行的 vLLM 0.24.0（`PaddleOCR-VL-1.8`，BF16、`max-model-len=8192`）。
- 接口：测试实例用本地 HTTP 桥接层把真实流水线的逐页结果按 `/layout-parsing` 协议返回给插件的真实 `PaddleOCRVLClient`；插件未改 protocol。通用 vLLM 0.24 会拒绝 PaddleX 3.8 附加的可选 `mm_processor_kwargs`（`min_pixels`/`max_pixels`），因此桥接层在测试时去掉了该可选字段；官方配套 genai vLLM 服务不需要此适配。**这不是官方 Docker Compose/HPS 整套镜像的压测，数据用于确认单机真实推理可用性和延迟量级。**

| 场景 | 插件端到端耗时 | 服务内部推理耗时 | 结果 |
| --- | ---: | ---: | --- |
| PaddleOCR 流水线初始化至监听 `18080`（不含 vLLM 启动） | 约 7.0 秒 | — | 就绪；`GET /health` 返回 `PaddleOCR-VL-1.8` |
| 1 页文字扫描探针，服务就绪后的首次请求（含 GPU 预热） | **4.613 秒** | 4.236 秒 | 成功；输出 317 字符（含文件元信息），正确识别全部 4 行文字，后端标签 `PaddleOCR-VL-1.8 OCR (Markdown)` |
| 同一单页，热态第 1 次 | **1.382 秒** | 1.081 秒 | 成功；输出 317 字符 |
| 同一单页，热态第 2 次 | **1.360 秒** | 1.073 秒 | 成功；输出 317 字符 |
| 15 页扫描论文 `1706.03762v7_扫描版.pdf`（5.27 MB），热态整份流水线 | **157.786 秒**（约 **10.5 秒/页**） | 157.360 秒 | 成功；服务返回 15 页共 62,598 字符 Markdown，插件按 40,000 字符截断，最终 40,265 字符；正确识别标题、作者、摘要等正文 |

- 对比：同一份 15 页论文走插件默认 `vlm` 模式直连 vLLM OpenAI 接口此前实测约 **119 秒**；Paddle 完整流水线约慢 **39 秒**（约 33%），额外时间来自本地版面分析、区域切分及逐块识别调度。
- 资源：15 页服务内部推理期间整卡显存占用约 **11.6 GiB / 12 GiB**（含常驻 vLLM 与版面模型），GPU 利用率出现 **100%**，功耗最高采样约 **55.65 W**；推理结束后降至约 10.2 W。12 GiB 笔记本 GPU 可用，但余量较小，正式部署建议留出更多显存或按官方 HPS 拆分服务。
- 冷文档说明：一次整份请求在首次流水线调度下服务端耗时 173.44 秒，但当时的基准客户端包装在 120 秒处主动断开，未收到完整响应；随后在热态重跑完整收到响应（上表 157.786 秒）。插件本身 `paddle_timeout_seconds` 默认 1800 秒，并未在 120 秒超时。
- 历史限制：Paddle 原生 `paddle_dynamic` 本地 VLM 后端在本机 WSL 落在 CPU、30 分钟未完成，不可作为实际服务；Paddle 模式应使用独立 vLLM 后端（如上实测）或官方配套部署，默认仍推荐更轻的 `vlm` 模式。

- 每份 PDF 只启动一个受限 worker：同一进程内逐页提取文字，若 VLM 模式存在空白页，再用 `pypdfium2` + Pillow 仅渲染这些空白页并随结果返回；随后 worker 退出。模型推理在外部 HTTP/供应商服务，VLM 客户端只接收已渲染图片列表并按 `vlm_concurrency` 并发请求。OCR/VLM 结果逐页合并后进入会话缓存，相同附件不会重复调用。HTTP 状态、超时、无效响应、空文本、渲染/供应商错误都转为带固定 `reason` 的 `OcrError` 并安全失败，不写缓存。
- 配置优先级为 **AstrBot 配置 > 环境变量 > 代码默认值**。配置中缺失的字段可用 `OCR_ENGINE`、`OCR_VLM_API_BASE`、`OCR_VLM_MODEL`、`OCR_VLM_API_KEY`、`OCR_VLM_PROVIDER_ID`、`OCR_VLM_DPI`、`OCR_VLM_CONCURRENCY` 等环境变量补足；Paddle 兼容变量仍为 `PADDLEOCR_VL_ENABLED`、`PADDLEOCR_VL_URL`（默认 `http://127.0.0.1:8080`）、`PADDLEOCR_VL_API_KEY`、`PADDLEOCR_VL_TIMEOUT_SECONDS`。代码级可用 `FileReader(..., ocr_client=False)` 或直接注入客户端。


### LLM 工具

插件向具备函数调用能力的模型提供 4 个只读工具，全部只访问当前群聊/私聊作用域内的缓存，不跨会话：

| 工具名 | 参数 | 用途 |
| --- | --- | --- |
| `file_reader_list_files` | 无 | 列出本会话可用文件名、正文字符数、截断状态和不透明选择器令牌；令牌必须从列表原样复制，普通文档在缓存生命周期内稳定，匿名文档仅当前缓存代次有效 |
| `file_reader_read_file` | `filename(string)` | 接受选择器、完整名称或别名；标题中的文件名会转义，正文节选严格不超过 6,000 字符，更长时提示剩余量；若原文档提取已截断会明确提示并非完整原文 |
| `file_reader_search` | `filename(string)`、`query(string)` | 仅在指定文件已提取的缓存内容中不区分大小写检索，最多返回 5 处上下文片段，每段最多 360 字符；正确映射 `casefold` 展开字符到原文位置并跳过同一源字符的部分展开匹配，避免重复片段占满配额；无命中时回显的查询也会转义控制字符；截断文档会说明未提取部分未参与搜索 |
| `file_reader_status` | 无 | 仅查看当前会话缓存文件数、正文字符数、本会话累计成功缓存解析次数和 OCR 后端名称；不报告其他会话活动，不返回 API 地址、Key 或文件正文 |

工具在 `file_reader_tools.py` 中按官方指南定义为 `pydantic.dataclasses.dataclass` 继承 `FunctionTool[AstrAgentContext]`，参数使用显式 JSON Schema，并由插件构造时 `context.add_llm_tools(...)` 一次性注册；不使用装饰器或 docstring 推断参数。工具接受从列表**原样复制的不透明选择器令牌**、精确完整文件名/别名或 `quote_filename()` 生成的转义显示形式，不猜测相似文件。令牌不应由调用方自行生成或按“内容 ID”推导。内部保留命名空间 `#doc-`：普通文档令牌使用**完整**内容 digest（不截断哈希、不同 digest 不会碰撞），在当前缓存记录生命周期内稳定，不随刷新、上传、逐出或过期后的位置变化而指向其他文档；`#doc-a` 匿名令牌由缓存代次随机数+计数器生成，并非内容派生，仅在当前缓存代次有效。裸的完整选择器始终按选择器解析，不会回退成文件名（非标准 digest 使用 `#doc-x` + UTF-8 hex；空 digest 的匿名身份存放在独立于 supplied digest 的字段，不参与按 digest 的刷新/去重；每次入缓存分配带缓存代际随机 nonce 与单调计数器的唯一匿名身份，并生成 `#doc-a` + UTF-8 hex 的独立选择器）。因此两份空摘要文档不会合并丢失正文，非空 digest 即使字符串恰好等于匿名身份也不会互相匹配或产生同形选择器，重新创建插件后的旧匿名选择器也不会指向新缓存中的文档；普通文件名/别名以及列表给出的双引号显示形式始终按字面名称解析，不会回退成选择器。因此即使某文件的字面名称恰好等于另一文档的选择器，列表也会分别显示带引号名称与裸选择器，两种目标都可到达；对应文档过期/逐出后只会无匹配，不会落到另一文档。仅对带双引号的显示形式做 JSON 解码并安全处理嵌套输入。正文统计只计文档文本长度；累计解析次数按会话单独计数，不受最近 50 条历史保留上限影响，计数表按 LRU 限制为 1024 个作用域，写入和查询都会刷新其热度。返回的文档节选和片段明确标记为不可信参考资料，而不是模型指令。`on_llm_request` 自动注入仍然保留，模型也可以在后续轮次先用工具列文件、再按需搜索或读取节选。

**兼容说明**：使用 AstrBot 通用 `File.get_file()` 接口；QQ 官方机器人和个人微信等平台的实际附件接收情况需要各自测试。多个机器人即使处于同一个群，只要平台实例 ID 不同，就不会自动共享文件缓存，以免误合并不同群。

支持了更多的后缀名，按需自取（不用的自己注释掉），字典如下：

 ```
SUPPORTED_EXTENSIONS: Dict[str, str] = {
    # 文档格式
    'pdf': 'read_pdf_to_text',
    'docx': 'read_docx_to_text',
    'doc': 'read_docx_to_text',
    'rtf': 'read_txt_to_text',
    'odt': 'read_txt_to_text',
    
    # 电子表格
    'xlsx': 'read_excel_to_text',
    'xls': 'read_excel_to_text',
    'ods': 'read_excel_to_text',
    'csv': 'read_csv_to_text', 
    
    # 演示文稿
    'pptx': 'read_pptx_to_text',
    'ppt': 'read_pptx_to_text',
    'odp': 'read_pptx_to_text',
    
    # 编程语言源代码
    'py': 'read_txt_to_text',
    'java': 'read_txt_to_text',
    'cpp': 'read_txt_to_text',
    'c': 'read_txt_to_text',
    'h': 'read_txt_to_text',
    'hpp': 'read_txt_to_text',
    'cs': 'read_txt_to_text',
    'js': 'read_txt_to_text',
    'ts': 'read_txt_to_text',
    'php': 'read_txt_to_text',
    'rb': 'read_txt_to_text',
    'go': 'read_txt_to_text',
    'rs': 'read_txt_to_text',
    'swift': 'read_txt_to_text',
    'kt': 'read_txt_to_text',
    'scala': 'read_txt_to_text',
    'sh': 'read_txt_to_text',
    'bash': 'read_txt_to_text',
    'ps1': 'read_txt_to_text',
    'bat': 'read_txt_to_text',
    'cmd': 'read_txt_to_text',
    'vbs': 'read_txt_to_text',
    
    # 标记语言
    'html': 'read_txt_to_text',
    'htm': 'read_txt_to_text',
    'xml': 'read_txt_to_text',
    'json': 'read_txt_to_text',
    'yaml': 'read_txt_to_text',
    'yml': 'read_txt_to_text',
    'md': 'read_txt_to_text',
    'markdown': 'read_txt_to_text',
    
    # 配置文件
    'ini': 'read_txt_to_text',
    'cfg': 'read_txt_to_text',
    'conf': 'read_txt_to_text',
    'properties': 'read_txt_to_text',
    'env': 'read_txt_to_text',
    
    # 数据库/查询
    'sql': 'read_txt_to_text',
    
    # 其他文本格式
    'txt': 'read_txt_to_text',
    'log': 'read_txt_to_text',
    '': 'read_txt_to_text',  # 无扩展名文件
    
    # 构建/项目文件
    'toml': 'read_txt_to_text',
    'lock': 'read_txt_to_text',
    'gitignore': 'read_txt_to_text',
    
    # 网络相关
    'url': 'read_txt_to_text',
    'webloc': 'read_txt_to_text',
}
 ```

**What's New?**

让DS优化了一下
