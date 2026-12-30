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

`ocr_engine=paddle` 使用官方 PaddleOCR 3.8.0（`PaddleOCR-VL-1.8` 流水线，PP-DocLayoutV4 + VLM）的独立服务：<https://www.paddleocr.ai/latest/version3.x/algorithm/PaddleOCR-VL/PaddleOCR-VL-1.8.html>。该模式下插件发送 PDF 的 Base64（`fileType:0`）并读取每页 `markdown.text`。注意：Paddle 原生 `paddle_dynamic` 后端在本机 WSL 实测落在 CPU 单核、30 分钟都未完成，不适合作为实际服务；若要 Paddle 完整流水线也应使用其 vLLM 后端/官方 Compose，或者直接选本文默认的 `vlm` 模式。

- 每份 PDF 只启动一个受限 worker：同一进程内逐页提取文字，若 VLM 模式存在空白页，再用 `pypdfium2` + Pillow 仅渲染这些空白页并随结果返回；随后 worker 退出。模型推理在外部 HTTP/供应商服务，VLM 客户端只接收已渲染图片列表并按 `vlm_concurrency` 并发请求。OCR/VLM 结果逐页合并后进入会话缓存，相同附件不会重复调用。HTTP 状态、超时、无效响应、空文本、渲染/供应商错误都转为带固定 `reason` 的 `OcrError` 并安全失败，不写缓存。
- 配置优先级为 **AstrBot 配置 > 环境变量 > 代码默认值**。配置中缺失的字段可用 `OCR_ENGINE`、`OCR_VLM_API_BASE`、`OCR_VLM_MODEL`、`OCR_VLM_API_KEY`、`OCR_VLM_PROVIDER_ID`、`OCR_VLM_DPI`、`OCR_VLM_CONCURRENCY` 等环境变量补足；Paddle 兼容变量仍为 `PADDLEOCR_VL_ENABLED`、`PADDLEOCR_VL_URL`（默认 `http://127.0.0.1:8080`）、`PADDLEOCR_VL_API_KEY`、`PADDLEOCR_VL_TIMEOUT_SECONDS`。代码级可用 `FileReader(..., ocr_client=False)` 或直接注入客户端。


### LLM 工具

插件向具备函数调用能力的模型提供 4 个只读工具，全部只访问当前群聊/私聊作用域内的缓存，不跨会话：

| 工具名 | 参数 | 用途 |
| --- | --- | --- |
| `file_reader_list_files` | 无 | 列出本会话可用文件名、字符数和是否被截断，供模型先选择目标 |
| `file_reader_read_file` | `filename(string)` | 返回指定文件的正文节选，最多 6,000 字符；更长时提示剩余量，建议改用搜索 |
| `file_reader_search` | `filename(string)`、`query(string)` | 指定文件内不区分大小写检索，最多返回 5 处上下文片段，不返回全文 |
| `file_reader_status` | 无 | 查看当前/全局缓存文件数、字符数、解析记录数和 OCR 后端名称；不返回 API 地址、Key 或文件正文 |

工具在 `file_reader_tools.py` 中按官方指南定义为 `pydantic.dataclasses.dataclass` 继承 `FunctionTool[AstrAgentContext]`，参数使用显式 JSON Schema，并由插件构造时 `context.add_llm_tools(...)` 一次性注册；不使用装饰器或 docstring 推断参数。工具按完整文件名/别名精确解析，不猜测相似文件；返回的文档节选和片段明确标记为不可信参考资料，而不是模型指令。`on_llm_request` 自动注入仍然保留，模型也可以在后续轮次先用工具列文件、再按需搜索或读取节选。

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
