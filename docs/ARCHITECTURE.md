# 架构说明

## 选择

首版使用 Python CLI 和 LibreOffice UNO。LibreOffice 是统一的 `.xls/.xlsx`
读写引擎；Python 负责参数、操作语义、输出安全和验证。

选择原因是纯 Go 生态没有成熟的旧版 `.xls` 写入实现，而当前运行环境已具备
LibreOffice 和 `python3-uno`。代价是存在外部进程依赖，保存时也可能重写文件
内部结构，因此验收采用逻辑级往返验证。

## 模块

- `cli.py`：命令、参数、JSON、退出码。
- `daemon.py` / `daemon_client.py`：用户级 LibreOffice 生命周期服务、实例发现和租约。
- `daemon_protocol.py` / `daemon_runtime.py`：本机控制帧、运行目录、实例文件和锁。
- `process_guard.py` / `process_management.py` / `windows_job.py`：Linux 存活 pipe
  守护和 Windows Job Object 进程树所有权。
- `engine.py`：启动隔离 LibreOffice、连接已有 UNO endpoint、工作簿读写与低层操作。
- `operations.py`：查看、查找、矩阵/范围、sheet、行和列的用户语义。
- `exporting.py`、`export_images.py`、`markdown.py` 分别负责只读目录导出、绘图提取和 Markdown 渲染。
- `fonts.py`：在 Unix-like 系统通过 fontconfig、在 Windows 通过字体注册表精确检查
  请求字体与系统解析字体。
- `locking.py`：按操作系统用户隔离工作簿命令，处理竞争等待和异常退出释放。
- `editing.py`：临时副本、原子发布和写后验证。
- `patching.py`：Patch v1 严格校验、顺序分派、失败定位和最终状态验证计划。
- `safety.py`：输入 SHA256、公式快照、声明范围策略、差异定位和验证报告。

首版保持少量模块，避免为单一引擎建立复杂插件体系。若未来加入第二种引擎，再
抽象公共接口。

默认路径由当前用户的轻量 daemon 拥有一个专属 LibreOffice 进程和隔离 profile。
CLI 通过 daemon 维护的实例文件发现控制端点，以带 token、instance/build/install 身份的
真实握手确认存活；实例文件和 PID 本身不是存活证明。CLI 在长控制连接上取得租约后
直接连接 UNO，daemon 不解析工作簿命令、不代理标准输入输出。工作簿关闭并确认无残留组件后，
健康 generation 可供下一条命令复用；空闲 300 秒后退出。

参数解析完成后，CLI 在校验工作簿输入之前取得当前操作系统用户的全局排他锁，并持有到
命令分派、工作簿关闭、验证与发布、租约释放全部结束。锁优先放在 `/run/user/<uid>`；
该目录不可用时使用 `/tmp` 下仅当前用户可访问的 `exceltool-<uid>` 目录。锁文件
可以长期存在，互斥状态由内核维护；Windows 使用当前用户临时目录中的锁文件和
`msvcrt` 字节锁。进程正常退出、异常退出或被终止时，文件描述符关闭，锁自动释放。

Windows 使用 `soffice.com` 启动独立 LibreOffice 进程，服务端 UNO accept 字符串不带
对象名，客户端解析地址仍请求 `StarOffice.ComponentContext`。Windows 启动允许更长的
UNO 就绪时间，并抑制打印机枚举；进程退出后对短暂占用的用户 profile 执行有限清理
重试。其他平台继续使用 `soffice` 和原有 UNO 参数。

读取和编辑工作簿共用同一把排他锁，因此不同工作簿也会串行。竞争者先做一次非阻塞
尝试，失败时只提示一次，然后阻塞等待，不轮询或自行重试。`--help`、`--version` 在
参数层直接结束，`font check` 只访问 fontconfig，三者不取得工作簿锁。调用方仍按串行
方式使用 ExcelTool；同一工作簿的连续修改通过单次 Patch 合并，多个工作簿按清单逐个
处理，使资源占用、输入版本和发布顺序保持可判断。Windows 锁等待使用有界间隔轮询
`msvcrt` 非阻塞锁，因为该 API 没有等价的阻塞调用；调用方仍只收到一次等待提示。

二维 JSON 是命令层的稳定数据边界：空值、数字、布尔、文本和公式由统一编解码
规则转换，不暴露 UNO 的 `CellContentType`。裸 JSON 用于单 sheet 管道，带元数据
JSON 用于审计和多 sheet 查看。每次调用只打开一个工作簿；公式管道按文本保存，
结构复制交由 UNO `copyRange`。
`view --tail N` 在每个 sheet 读取其有效区域后计算最后 N 行，因此多 sheet 查询
不会错误复用第一个 sheet 的行边界；列范围仍按普通 `--cols` 解析。
`sheet info` 复用同一有效区域计算，以只读方式返回一个或全部 sheet 的范围、行列数
和最后行列，不保存工作簿。只有格式的尾部单元格可能被 LibreOffice 计入有效区域。
样式元数据只附加到 json-full；文本单元格的字体、字号和字体颜色通过整段 text cursor
写入，背景色通过单元格属性写入，避免混淆字符样式与单元格样式。验证按内容脚本选择
相关字体槽，并保留三个字体脚本槽、字体颜色与背景色的实际值以展示保存结果。
单格不建立独立编辑协议：`write` 的一格二维数组、`clear --range CELL` 和
`style --range CELL` 分别复用矩阵写入与范围编辑路径。
批注使用独立的 `comment --cell CELL --text TEXT` 命令，因为批注不是单元格内容或
样式；它通过 sheet annotations 写入或替换，并在重开后同时验证批注文本与原内容。

## Markdown 目录导出

`export` 在同一工作簿锁及会话内只读打开文件。按内容类型查询非空区域，读取
显示文本和合并范围。绘图独立遍历，不受有文字的末行末列限制。XLSX 按包内关系
从工作表定位绘图和原图，XLS 使用 UNO 绘图层。XLSX 的 DISPIMG 按固定 ID 查
cellimages 及其关系。带 vm 的单元格通过 valueMetadata、futureMetadata 和富数据记录
查结构，只将 _localImage 的 LocalImageIdentifier 解析为本地媒体关系。已确认图片
的缓存值由引用或缺失提示替代，其他值保留。按锚点排序后逐次编号，格式根据
实际字节识别。会话保留已连接的 UNO 上下文，只有导出图片时才在该 LibreOffice
实例中创建 GraphicProvider 并解码暂存文件。解码失败的图片不生成链接，原位记录
缺失原因。渲染器根据行列关系区分标题、段落和有明确表头的连续区域。

工作表名经跨平台文件名处理后同时用于文档和图片子目录。按原名优先、名称排序分配
唯一名称，保留 index，避开大小写和 Unicode 规范化冲突。仅索引依赖工作簿表序。

导出在输出目录同级暂存。检查 Markdown 回读、引用顺序、目标文件和源文件哈希后
才发布目录。文件、符号链接和非空目录不能作为目标。完整结果和有缺失提示的结果
都返回已发布目录，分别使用 `complete` 和 `partial`。后者在原位置与摘要列出原因。
源文件、写入或引用校验失败使用现有非零错误码，返回 `failed`，不进入编辑或保存流程。

## 写入流程

1. 取得当前用户的全局工作簿命令锁。
2. 校验输入、可选 SHA256、目标和输出模式。
3. 在临时目录复制输入文件，并确认副本 SHA256 与初始输入一致。
4. 使用独立 LibreOffice 用户配置打开副本，记录原始公式快照。
5. 执行一个明确操作；非结构操作核对声明范围外公式，再记录保存前公式快照。
6. `.xls` 保存前按 `FormulaResultType2` 原样重赋字符串结果的普通公式，并再次核对
   全部公式文本；字符串结果数组公式不能安全逐格处理时拒绝保存。
7. 保存为原格式；`.xlsx` 工作表视图显式保存 OOXML 默认值
   `defaultGridColor=true` 或 `colorId=64` 时，分别移除相应的冗余属性，避免 WPS 将默认
   网格线错误显示为虚线。其他网格颜色设置保持不变。
8. 重新打开候选文件，先核对全部最终公式，再验证目标操作结果。
9. 就地发布前重新核对原路径 SHA256；验证成功后发布到 `--out`，或原子替换
   输入文件。备份由调用者在命令外显式决定。
10. 关闭 LibreOffice、清理临时资源并释放命令锁。

Patch 复用同一写入流程，但第 5 步在一个 workbook 实例上按数组顺序执行多个
操作。操作完成后生成最终验证计划；计划只比较稳定的逻辑契约，不比较
LibreOffice 保存时可能规范化的内部直接样式表示。行操作和 sheet 复制验证最终
内容、公式、有效样式与行高，明确样式和硬样式清除验证目标单元格，sheet 名称及
顺序验证结构；列操作还验证最终列宽。`.xls/.xlsx` 的列宽存储单位不同，重开验证
允许 0.1 mm 的格式量化误差。整个 patch 仍只调用一次 `save` 和一次只读重开。

公式快照通过 UNO `queryContentCells(FORMULA)` 查询公式区域，不按有效区逐格
全量扫描。普通 write/clear 将明确内容目标加入允许变化集合；style、comment 和
col.autofit 不允许操作阶段改变公式。包含 sheet/行/列结构操作的 Patch 首版不做
原始坐标到最终坐标的通用语义映射，但保存前最终公式到重开状态仍必须逐个一致。

列宽自适应通过 UNO `OptimalWidth` 计算后立即施加毫米上限，只在显式
`col autofit` 或 `col.autofit` patch 操作中发生。`find` 和 `view` 通过同一
`resolve_window` 路径解析行、列、矩形、末尾及正方区域；`find` 只读遍历选定
sheet 的解析结果，不修改、保存或发布工作簿。

`find --regex` 使用 Python 标准 `re` 的 `search` 语义，并与普通 `find`、`view`
复用完全相同的 sheet 和范围规则。命令层在启动 LibreOffice 前预编译表达式；
调用者根据工作簿大小自行决定是否缩小范围。标准 `re` 不提供可靠的单次匹配超时，
因此文档要求使用简单正则并避免容易产生灾难性回溯的写法。

列宽 JSON 同时保留操作时的 `width_mm` 和重开后的 `actual_width_mm`。Patch 的
验证计划会跟踪后续列插入、删除和复制造成的坐标移动，通过 `final_column` 报告
最终位置；已被后续操作删除的列用 `null` 明确表示，不伪造实际宽度。

## 故障

- `2` 参数错误。
- `3` 文件或 sheet/range 目标错误。
- `4` 格式或功能不支持。
- `5` LibreOffice 编辑或保存失败。
- `6` 写后验证失败。

错误不触发另一引擎、格式转换或伪成功。

daemon 的完整控制协议、状态机、双平台进程所有权和故障语义见
[轻量 Daemon 设计](DAEMON_DESIGN.md)。`--no-daemon` 显式保留每条命令独立启停的旧路径；
编辑命令在 daemon 模式中于同一 generation 保存、关闭并从磁盘重开验证，一次性模式
仍使用两个冷启动 session 作为隔离对照。
