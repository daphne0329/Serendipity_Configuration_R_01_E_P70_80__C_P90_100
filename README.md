# R_01：R区间候选新闻分配服务

本包对应 `R_01_E_P70_80__C_P90_100`：探索70≤p<80，谨慎90≤p≤100。区间已用于离线生成候选表，线上不重新计算向量、R、U、S或百分位，也不调用评分API。

本服务按画像返回 **4篇常规＋4篇谨慎＋4篇探索，共12篇**。Qualtrics负责随机分组，并按既定八组规则使用其中6篇。服务不接收组别，也不决定享乐／功利情境。当前包的本地技术检查不等于Railway已部署、Qualtrics已联通或参与者预测试已完成。

## 文件及材料

| 文件 | 用途 |
|---|---|
| `app.py` | Flask接口、参数校验、材料读取及12篇分配 |
| `config.json` | 部署标识、固定文件名、主题编码、各类数量、离线参数说明 |
| `R_Interval_Candidates_E_P70_80_C_P90_100.xlsx` | 用户已放入的候选Excel；程序只读，不修改 |
| `manifest.json` | 文件校验值、实际表名／列名／数量与来源记录 |
| `requirements.txt` | 固定直接依赖版本；Windows跳过仅用于Linux的Gunicorn |
| `railpack.json` | Railway使用Railpack时的生产启动命令 |
| `.python-version` | Python 3.13运行系列 |
| `qualtrics_fields.tsv` | 全部57个成功返回字段，可用Excel或文本编辑器查看 |
| `.gitignore` | 排除缓存、临时文件与本地环境文件 |
| `README.md` | 部署与接口说明 |

实际工作表：`Normal`（80篇）、`Cautious`（180篇）、`Exploratory`（180篇）。三表实际列名完全相同：

```text
Article ID
Primary Topic
Cross-Topic
Title
Article Text
R_Politics
R_Entertainment
R_Technology
R_Sports
```

程序按列名访问，额外S列可保留而不参与在线筛选。未来另一方案可以使用同一份app.py，但须配套该方案自己的config、manifest及实际Excel；本轮没有生成RU部署包。

启动时核对Excel的SHA256、工作表、列名、合法主题、唯一ID及各画像供给。材料不一致时中止启动。所有28个常规／目标子池必须各至少有4篇，不通过换标签、换类型或少返回文章补足。R列仅做数据完整性检查，不用于在线重新排名。

## 请求接口

- 方法：`POST`
- 路径：`/generate-recommendation`
- 请求格式：`application/json`
- 必填参数：`preferred`、`rarely_read`、`participant_id`

| 参数名 | Qualtrics类型 | 内容 |
|---|---|---|
| `preferred` | Number（数字） | 最喜欢主题A的编码 |
| `rarely_read` | Number（数字） | 很少阅读主题B的编码 |
| `participant_id` | String（文字） | 同一份答卷内稳定且不同答卷之间唯一的编号 |

| 编码 | 规范主题名称 |
|---|---|
| 1 | Politics（政治） |
| 2 | Sports（体育） |
| 3 | Entertainment（娱乐） |
| 4 | Technology（科技） |

数字1与字符串"1"均可识别；数值1.0也按整数1识别。空值、小数1.5、布尔值、多值、超范围值、未解析的题目引用均拒绝。A必须不同于B。旧参数`non_preferred`会明确报错，不做静默兼容或默认主题回退。

`participant_id`是文字，允许1—128位字母、数字、下划线、点、冒号或连字符。建议使用Qualtrics本次答卷的`ResponseID`（答卷编号），不使用姓名或邮箱。不要让所有正式参与者共用一个固定值；不要每次刷新生成新编号。

固定数字测试示例：

```json
{
  "preferred": 1,
  "rarely_read": 4,
  "participant_id": "R01_TEST_001"
}
```

该示例表示喜欢政治、很少阅读科技；测试编号仅用于联调。数字字符串测试将两个主题值写为"1"、"4"，其余不变，应得到相同响应。

## 分配方法与重试

常规硬资格为`Primary Topic=A`且`Cross-Topic`为空；谨慎与探索硬资格均为`Primary Topic=B`且`Cross-Topic=A`，分别从对应工作表读取。

为保持同一答卷重试一致，使用稳定答卷编号、规范化后的A／B、部署标识、候选Excel校验值和固定方法标识生成SHA256种子，再为每个候选文章ID产生哈希顺序，各取前4篇。这是按参与者编号确定的、无放回的伪随机分配，不按R排序，也不保证不同参与者间文章次数精确均衡。不同参与者允许重复使用文章。

同一`participant_id`＋同一A／B＋同一部署标识／Excel／分配方法，始终得到相同12篇和编号，包括重试、进程重启及多个工作进程；无需数据库。相同输入的`Assignment_ID`也保持。请求顺序或并发不改变结果。

**此实现没有服务端首次分配数据库。**如果同一个编号改了A／B，或者更换Excel／部署／方法，会产生新的分配，服务不能自行判断这是不是已经开始阅读后的非法更改。因此Qualtrics在进入阅读前须保存首次结果，进入阅读后保持画像、服务地址及材料配置不变，并保存实际展示的六篇与顺序。新答卷取得新ResponseID时也视为新分配。服务只返回12篇，不能据此认定哪6篇已实际呈现。

各类第1、2号是伪随机返回位置，不是最高相关性的两篇。文章ID去重已实施；不同文章是否报道同一事件尚未完成材料核查，不能将ID不重复称为事件去重完成。

## 成功返回字段

所有返回值平铺在一个JSON对象内，不使用嵌套文章数组，便于沿用Web Service的字段映射。共48个文章字段＋9个状态／关联字段＝57个。

| 类别／编号 | 文章ID | 标题 | 完整正文 | 原主主题 |
|---|---|---|---|---|
| 常规1 | Prefer_Article1_ID | Prefer_Article1_Title | Prefer_Article1_Text | Prefer_Article1_Topic |
| 常规2 | Prefer_Article2_ID | Prefer_Article2_Title | Prefer_Article2_Text | Prefer_Article2_Topic |
| 常规3 | Prefer_Article3_ID | Prefer_Article3_Title | Prefer_Article3_Text | Prefer_Article3_Topic |
| 常规4 | Prefer_Article4_ID | Prefer_Article4_Title | Prefer_Article4_Text | Prefer_Article4_Topic |
| 谨慎1 | Cautious_Article1_ID | Cautious_Article1_Title | Cautious_Article1_Text | Cautious_Article1_Topic |
| 谨慎2 | Cautious_Article2_ID | Cautious_Article2_Title | Cautious_Article2_Text | Cautious_Article2_Topic |
| 谨慎3 | Cautious_Article3_ID | Cautious_Article3_Title | Cautious_Article3_Text | Cautious_Article3_Topic |
| 谨慎4 | Cautious_Article4_ID | Cautious_Article4_Title | Cautious_Article4_Text | Cautious_Article4_Topic |
| 探索1 | Exploratory_Article1_ID | Exploratory_Article1_Title | Exploratory_Article1_Text | Exploratory_Article1_Topic |
| 探索2 | Exploratory_Article2_ID | Exploratory_Article2_Title | Exploratory_Article2_Text | Exploratory_Article2_Topic |
| 探索3 | Exploratory_Article3_ID | Exploratory_Article3_Title | Exploratory_Article3_Text | Exploratory_Article3_Topic |
| 探索4 | Exploratory_Article4_ID | Exploratory_Article4_Title | Exploratory_Article4_Text | Exploratory_Article4_Topic |

九个状态／关联字段：

| 字段 | 含义 |
|---|---|
| Status | 成功值为ok |
| Deployment_ID | R_01_E_P70_80__C_P90_100 |
| Pool_SHA256 | 实际候选Excel的校验值 |
| Assignment_ID | 这12篇有序分配的标识 |
| Preferred_Code | 实际解析出的A编码 |
| Preferred_Topic | 实际解析出的A主题名称 |
| Rarely_Read_Code | 实际解析出的B编码 |
| Rarely_Read_Topic | 实际解析出的B主题名称 |
| Returned_Count | 12 |

`Text`直接保留Excel中的`Article Text`，不是二次摘要；`Topic`直接来自`Primary Topic`，不改成偏好A。当前Excel没有图片，所以不返回`Picture`；不返回旧`Summary`或服务器日期`Today`。页面虚拟作者及参与者本地日期继续由现有阅读页面处理。R／S及类型标签不作为参与者显示字段。标题和正文是原始文字，前端应按文字安全插入页面；本包不生成HTML阅读页。

## 八组实际取用

N1—N4对应Prefer_Article1—4；C1—C4对应Cautious_Article1—4；E1—E4对应Exploratory_Article1—4。

| 组别 | 情境 | 类型 | 占比 | 使用的六篇 |
|---|---|---|---|---|
| G1 | 享乐 | 谨慎 | 低 | N1、N2、N3、N4、C1、C2 |
| G2 | 享乐 | 谨慎 | 高 | N1、N2、C1、C2、C3、C4 |
| G3 | 享乐 | 探索 | 低 | N1、N2、N3、N4、E1、E2 |
| G4 | 享乐 | 探索 | 高 | N1、N2、E1、E2、E3、E4 |
| G5 | 功利 | 谨慎 | 低 | N1、N2、N3、N4、C1、C2 |
| G6 | 功利 | 谨慎 | 高 | N1、N2、C1、C2、C3、C4 |
| G7 | 功利 | 探索 | 低 | N1、N2、N3、N4、E1、E2 |
| G8 | 功利 | 探索 | 高 | N1、N2、E1、E2、E3、E4 |

该表是取用关系，最终屏幕排列仍由Qualtrics按后续确定的规则实现，并保存实际顺序。后测复用首次实际展示的六篇，不重新抽取。后台类型前缀不显示给参与者。

## GitHub → Railway

1. 将本文件夹的全部10个文件放入一个GitHub仓库根目录，保留Excel完整名称、`.python-version`与`railpack.json`。服务使用自身目录下的相对文件位置，不读取本机D盘或项目其他目录。
2. 在独立Railway服务中连接该仓库，使用Railpack构建。`railpack.json`已经指定启动命令；若服务设置中有旧Start Command，须核对一致。无需OpenAI密钥，不需要评分脚本、额外数据库或额外持久卷。
3. 生产启动命令为：

   ```sh
   gunicorn --bind 0.0.0.0:$PORT --workers 2 --threads 4 --timeout 60 app:app
   ```

   由Railway提供`PORT`。Gunicorn只在Linux部署环境安装；Windows本地检查使用Flask测试客户端或`python -B app.py`，不能用Windows本地结果冒充Gunicorn／Railway验证。
4. 部署后检查`/health`：应返回`Status=ready`、当前部署标识、Excel校验值及80／180／180数量。可把Railway Healthcheck Path（健康检查路径）设置为`/health`。
5. 取得本服务HTTPS域名，再将Qualtrics的URL设为“该域名＋`/generate-recommendation`”。浏览器地址栏直接打开该POST路径会得到405；这是请求方法不符，不等于服务没有启动。

当前包固定直接依赖版本，`.python-version`指定3.13系列。不要把父级整个研究目录上传为本服务根目录；不要在参与者阅读期间切换池或自动指向最新文件。

## Qualtrics接入与排查

1. Web Service放在前测两题完成并提交之后。使用Method（方法）`POST`、Body Parameters（请求体参数）`application/json`。
2. `preferred`和`rarely_read`分别通过新问卷对应题目的Piped Text（引用文本）菜单生成Selected Choices Recode（所选选项编码）。不直接照搬旧QID5／QID7，也不以选项显示位置代替编码；两题都应符合本包的1政治／2体育／3娱乐／4科技映射。
3. `participant_id`使用稳定答卷标识。可在Web Service之前使用内置Embedded Data（嵌入式数据）`ResponseID`，再由Piped Text菜单生成该字段引用；不要自行给ResponseID填固定值。实际问卷联调时确认解析为非空且跨页／重试不变；若为空，先修正取值，不在服务中退回随机编号。
4. 先用上面的固定测试值完成Test URL（测试地址）。再用数字字符串测试，最后才替换为动态引用，并完整Preview（预览）问卷。编辑器单独Test URL可能没有当前答卷答案，不能仅凭它判定动态引用可用。
5. 成功后选择全部57个字段加入Embedded Data。建议左右字段名保持一致，参照`qualtrics_fields.tsv`。**Fire and Forget（发出后不等待）保持不勾选**，否则不会等待并保存返回字段。
6. 保存解析后的两主题、部署／分配标识及全部文章ID；确认Status=ok且Returned_Count=12后才进入阅读。失败或缺少内容时进入技术错误处理，不展示空白新闻、不临时换组或替换文章。只有全部内容准备完成后才启动页面阅读计时。
7. 核对12种A≠B画像以及八组取用，检查真实题目选择与返回主题一致。后续在Qualtrics实际记录显示的六篇ID及顺序；本包不自动替你创建这些前端记录。

错误响应使用HTTP 400／415等状态，字段为`Status=error`、`Error_Code`、`Error_Message`（英文）、`Error_Message_ZH`（中文）；不包含文章字段。错误码包括：MISSING_PARAMETER（缺参数）、LEGACY_PARAMETER（旧参数名）、INVALID_TOPIC_CODE（主题编码非法）、UNRESOLVED_REFERENCE（引用未解析）、SAME_TOPICS（两主题相同）、INVALID_PARTICIPANT_ID（答卷标识非法）、MALFORMED_JSON（JSON无效）、JSON_REQUIRED（请求格式错误）、UNEXPECTED_PARAMETER（多余参数）。

## 变更与验证边界

2026-12-02本地核验已完成：10个测试项全部通过，覆盖12种画像、96种组别取用组合、52个非法输入、14种材料／配置异常拦截、40次并发请求、独立进程重启、复制到独立目录运行，以及3次真实本机HTTP请求。Excel核验前后SHA256一致；隔离环境依赖检查通过。过程记录位于项目`90_Workspace/logs/Railway_Deployments/R_01_validation.json`，核验脚本位于`90_Workspace/scripts/Railway_Deployments/validate_r01.py`。这些文件不属于部署运行依赖。

本包是可部署代码和固定材料，不是线上完成声明。新问卷实际QID、ResponseID引用、外部调用、页面呈现和回答保存仍需在用户账号中联调。事件去重与感知操纵验证未完成。历史PDF中的Internal Topic、Hybrid、旧Relevance_*及旧前百分比筛选不在本实现中。

普通代码修正继续维护R_01；改变科学参数时按用户规则建立R_02等新参数包，并配套已离线生成的候选Excel和记录。不要只改config中的区间数字就视为完成新选材。Excel保持可编辑；修改后须先核查并更新配套manifest，否则本服务会拒绝启动。

开发／核验脚本及日志放在项目90_Workspace中，不放入部署包，不作为运行依赖。

## 核对过的官方资料

- [Railpack配置文件](https://railpack.com/config/file/)：`railpack.json`及`deploy.startCommand`。
- [Railpack Python支持](https://railpack.com/languages/python)：Python版本文件和requirements安装。
- [Railway Flask部署](https://railway.com/guides/flask)：GitHub部署与Gunicorn。
- [Qualtrics Web Service](https://www.qualtrics.com/support/survey-platform/survey-module/survey-flow/advanced-elements/web-service/)：参数、字段保存和Fire and Forget。
- [Qualtrics引用文本](https://www.qualtrics.com/support/survey-platform/survey-module/editing-questions/piped-text/piped-text-overview/)：从实际题目生成引用及提交顺序。
- [Qualtrics嵌入式数据](https://www.qualtrics.com/support/survey-platform/survey-module/survey-flow/standard-elements/embedded-data/)：ResponseID等内置字段。
