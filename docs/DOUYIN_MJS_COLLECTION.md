# 抖音 `douyin_export.mjs`：数据从哪里抓、如何导出

本文记录参考项目 [Xavier-168/data-scientist-community](https://github.com/Xavier-168/data-scientist-community) 中 `scripts/douyin_export.mjs` 的现有实现。重点说明它访问的页面、读取的数据、导出过程和本地文件；不把尚未实现的账号后台抓取描述成现有功能。

> 该脚本面向用户本人有权限访问的抖音创作者后台。用户需在本机可见浏览器中自行登录。平台页面和导出字段可能变化；应遵守平台规则，不尝试绕过验证码、访问控制或风控。

## 1. 一句话概括

脚本先进入抖音创作者中心的**作品管理页**，从该页加载的作品列表响应中发现作品 ID、标题和发布日期；随后逐个打开作品详情页，使用页面上的“导出”功能，分别从“总览”和“流量分析”下载作品数据表。它主要采集的是**作品级数据**，不是完整的账号粉丝、收益或受众后台报表。

## 2. 会访问哪些页面

### 2.1 作��管理页

```text
https://creator.douyin.com/creator-micro/content/manage
```

这是作品列表入口。页面在本机 Playwright 浏览器中打开，并使用用户自行完成的登录状态。

脚本监听页面网络响应，识别作品列表请求路径：

```text
/janus/douyin/creator/pc/work_list
```

这是随创作者页面加载产生的站点请求，不是项目维护者提供的服务。代码从响应 JSON 的多个兼容字段中查找列表：

```text
items / aweme_list / list
```

列表用于发现作品目标，脚本读取并整理的基础信息包括：

- 作品 ID（兼容 `id`、`aweme_id`、`item_id`、`group_id`）
- 标题（兼容 `title`、`description`、`desc`、`name`）
- 创建/发布时间（来自 `create_time`，转换为日期）

源码位置：[`douyin_export.mjs` 的列表响应解析与监听](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L999-L1079)。

列表会随着页面滚动加载。代码通过作品数量、日期范围、分页游标、是否还有下一页及多轮无新数据等条件决定何时停止扫描。日期范围和作品数量通过配置控制。源码位置：[`douyin_export.mjs` 的扫描循环和候选列表处理](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L1081-L1232)。

### 2.2 单个作品详情页

每个候选作品会打开：

```text
https://creator.douyin.com/creator-micro/work-management/work-detail/{作品ID}?enter_from=content
```

例如：

```text
https://creator.douyin.com/creator-micro/work-management/work-detail/123456789?enter_from=content
```

详情页访问失败时，代码会对瞬时导航问题进行有限重试。到达详情页后，脚本检查页面是否出现“不可查看数据”“暂无数据”“暂无权限”等提示；遇到不可查看的作品会跳过，而不是伪造空指标。源码位置：[`buildDetailUrl` 与详情页导航](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L229-L236)、[`exportWorkFromDetailPage`](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L934-L997)。

## 3. 详情页里导出什么

脚本在作品详情页定位两个 Tab：

```text
总览
流量分析
```

并点击页面上标记为“导出”的按钮，等待浏览器下载文件。当前代码按以下数量尝试导出：

| 页面区域 | 预期导出文件数 |
|---|---:|
| 总览 | 2 |
| 流量分析 | 3 |
| 合计 | 5 |

下载文件的**具体列名和指标由抖音后台当时实际生成的文件决定**，脚本并没有在这里固定完整的指标字段清单。不同账号、作品、权限、后台版本或已开放的数据可能导致文件字段不同。

这类作品数据可能包含播放、互动、流量来源或观看效果等指标，但要以每次实际导出的 Excel 表头为准。实现时应保存或检查原始表头，再做字段映射；不要因为某字段在部分账号出现，就假定所有账号都能导出该字段。

下载触发和 Tab 选择逻辑见[`triggerDownload` / `exportFromTab`](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L857-L932)。

## 4. 下载不完整时怎么处理

代码期望一条作品得到 5 个导出文件。如果实际下载数量不足：

1. 删除本次已下载的部分文件；
2. 刷新该作品详情页；
3. 再尝试“总览”和“流量分析”导出；
4. 仍然不足 5 个时，将该作品标记为不完整并跳过后续合并。

详情导航使用有限重试；连续出现瞬时网络/导航问题时会暂停后续作品，并保留已成功处理的结果。源码位置见[`详情导出重试与完整性判断`](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L974-L997)及[`候选作品处理循环`](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/douyin_export.mjs#L1259-L1467)。

## 5. 抓到的数据如何变成 Excel

### 5.1 原始详情文件 -> 单作品合并文件

`douyin_export.mjs` 调用：

```text
scripts/merge_exports.py
```

每条作品成功导出后，将该作品的多个原始 Excel 合并为一个单行文件，文件名类似：

```text
merged-2026-01-01-123456.xlsx
```

合并表写入基础元信息：

```text
作品ID
标题
发布日期
```

其他字段来自后台导出表。来源占比表会将来源展开到列名；同名指标值冲突会写入旁边的 `.conflicts.txt` 文件。

源码：[`merge_exports.py`](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/merge_exports.py)。

### 5.2 多个单作品文件 -> 作品总表

`douyin_export.mjs` 之后调用：

```text
scripts/merge_all_videos.py
```

输出文件默认名：

```text
all_videos.xlsx
```

它把每个单作品合并文件的第一行合入总表，按 `作品ID` 去重，保留文件修改时间最新的一份；再按发布日期排序。基础列置于最前面，其他列按导入文件出现顺序汇总。空值会在此阶段按数值列/百分比列规则填为 `0` 或 `0%`，因此如果要保留“未知”和“实际为零”的区别，建议在新的快照导出流程中重新定义空值处理规则。

源码：[`merge_all_videos.py`](https://github.com/Xavier-168/data-scientist-community/blob/main/scripts/merge_all_videos.py)。

### 5.3 运行状态与辅助文件

现有脚本还会写入：

- `summary.csv`：作品 ID、标题、发布日期、合并文件名和原始文件名。
- `processed_ids.json`：已处理作品 ID，用于后续运行跳过已处理作品。
- `douyin_progress.json`：任务阶段和进度状态。
- 错误截图：详情页采集异常时，尝试保存页面截图供本机排查。

成功合并后，脚本会删除该作品临时下载的原始表，再保留合并文件、汇总记录和已处理 ID。具体位置由运行配置指定，默认基于项目的下载目录。

## 6. 哪些数据当前没有由这个 MJS 明确采集

从 `douyin_export.mjs` 当前的主链可以确认，它的目标是作品列表和单作品详情导出。**不能仅凭该脚本推断它已经采集以下账号级数据：**

- 账号粉丝数历史；
- 账号关注数或获赞总量快照；
- 粉丝画像（地域、年龄、性别等）；
- 账号整体收益；
- 直播场次和直播经营数据。

要增加账号级报表，需要先在本人后台实际确认对应页面、指标口径、统计周期和可用导出方式，再实现独立采集与清洗逻辑。若后台未提供某数据，应保持缺失，不用作品列表数据推算或填造。

## 7. 本地授权与隐私边界

- Playwright 在用户本机打开浏览器；用户自行完成登录。
- 登录 Profile 和下载文件应放在用户数据目录，不应提交到代码仓库。
- 只访问用户本人有权限查看的创作者数据。
- 不尝试规避验证码、登录保护、权限检查或风控。
- 控制采集频率；如后台要求重新验证或显示安全校验，应由用户按平台正常流程处理。
- 平台页面和导出字段可能改版，生产使用前需要人工检查页面和导出表头。

## 8. 对 Windows 版本的建议

1. 复用 Playwright 的可见浏览器和用户手动登录流程。
2. 将 Profile、原始下载、合并文件、状态 JSON 和四份最终 Excel 放到 `%LOCALAPPDATA%` 下的应用目录。
3. ID 按文本处理；作品指标不要只覆盖最新值，而应按 `video_id + captured_at` 保存多次快照。
4. 区分“后台未提供”“采集失败”和真实零值。
5. 先用少量本人作品验证：列表发现、详情导航、5 个导出文件完整性、合并列、作品去重和重复运行结果。
6. 账号资料/指标采集作为新增模块开发，不要将现有作品采集脚本误认为已有账号看板采集能力。
