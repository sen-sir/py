# 抖音创作者数据导出与四份 Excel 设计

本文以项目中的 `scripts/douyin_export.mjs` 为参考，说明如何实现抖音账号和作品数据的本地导出，并最终生成四份 Excel：

1. `douyin_accounts.xlsx`
2. `douyin_account_metric_snapshots.xlsx`
3. `douyin_videos.xlsx`
4. `douyin_video_metric_snapshots.xlsx`

本文不使用 `collection_runs`；历史数据通过快照表中的 `captured_at` 字段保存。

> 仅采集用户本人有权访问的创作者后台数据。用户需在本机浏览器中自行登录，并遵守平台条款、访问频率限制和安全校验要求。

---

## 1. 现有抖音导出流程

主要参考文件：

```text
scripts/douyin_export.mjs
scripts/merge_exports.py
scripts/merge_all_videos.py
scripts/platform_source_rows.py
scripts/core/paths.py
```

现有流程：

```text
启动 Playwright 持久化浏览器
  -> 打开抖音创作者中心
  -> 用户扫码或登录
  -> 扫描作品管理页
  -> 获取作品 ID、标题、发布日期
  -> 打开每个作品详情页
  -> 导出“总览”和“流量分析”数据
  -> 合并每个作品的多个 Excel
  -> 汇总为作品总表
  -> 清洗为统一字段
```

作品管理页：

```text
https://creator.douyin.com/creator-micro/content/manage
```

作品详情页：

```text
https://creator.douyin.com/creator-micro/work-management/work-detail/{作品ID}?enter_from=content
```

作品列表响应接口中包含：

```text
/janus/douyin/creator/pc/work_list
```

---

## 2. `douyin_export.mjs` 的主要逻辑

### 启动浏览器

脚本使用 Playwright 持久化浏览器上下文：

```javascript
chromium.launchPersistentContext(userDataDir, {
  headless: false,
  acceptDownloads: true,
});
```

这样可以保存登录状态。Windows 版建议将 Profile 放到：

```text
%LOCALAPPDATA%\YourApp\Douyin\profiles\douyin
```

不要把 Cookie 或浏览器 Profile 提交到 Git。

### 检查登录状态

脚本通过 URL、页面文字和创作者中心 DOM 标记判断登录状态。

登录标记包括：

```text
扫码登录
请扫码登录
登录抖音创作者中心
登录后即可查看
账号登录
验证码登录
```

已登录标记包括：

```text
内容管理
作品管理
数据中心
```

首次登录建议使用可见浏览器：

```text
HEADLESS=false
```

### 扫描作品列表

脚本监听作品列表响应：

```text
/janus/douyin/creator/pc/work_list
```

兼容读取以下可能存在的作品列表字段：

```javascript
data.items
data.aweme_list
data.list
```

每个作品至少提取作品 ID、标题和创建时间/发布日期。作品 ID 可能来自：

```javascript
item.id
item.aweme_id
item.item_id
item.group_id
```

作品 ID 必须转成字符串：

```javascript
const id = String(
  item?.id ||
  item?.aweme_id ||
  item?.item_id ||
  item?.group_id ||
  ''
);
```

### 日期和分页

脚本支持：

```text
MIN_PUBLISH_DATE
MAX_PUBLISH_DATE
VIDEO_LIMIT
```

作品按发布日期倒序排列，之后再按数量限制。

停止扫描的条件包括：

- 已达到作品数量上限；
- API 返回没有下一页；
- 游标已经越过最小日期；
- 多轮扫描没有发现新作品；
- 平台声称还有下一页，但连续多轮没有新作品或游标变化。

### 逐条导出作品详情

详情页检查以下情况：

```text
不可查看数据
暂不可查看
暂无数据
暂无权限
无法查看数据
```

如果作品不可查看，则跳过该作品。

详情页导出两个 Tab：

```text
总览
流量分析
```

脚本预期：

```text
总览：2 个文件
流量分析：3 个文件
合计：5 个文件
```

导出文件不足时：

1. 删除本轮已经下载的文件；
2. 刷新作品详情页；
3. 再次尝试导出；
4. 如果仍不完整，则跳过合并该作品。

---

## 3. 单作品 Excel 合并

合并文件：

```text
scripts/merge_exports.py
```

调用方式：

```bash
python scripts/merge_exports.py \
  --output merged-2026-01-01-123456.xlsx \
  --title "作品标题" \
  --date "2026-01-01" \
  --work-id "123456" \
  --files file1.xlsx file2.xlsx file3.xlsx
```

合并规则：

- **单行表格**：逐列合并到作品记录中。
- **来源占比表**：若表中有“来源”“来源占比”，按来源展开字段，例如 `播放量_推荐页`、`播放量_搜索`。
- **多行表格**：非来源占比表按行号展开，例如 `指标_row1`、`指标_row2`。
- **字段冲突**：相同字段存在不同值时记录到 `merged-日期-作品ID.conflicts.txt`。

最终单作品表至少包含：

```text
作品ID
标题
发布日期
```

其他字段根据抖音后台实际导出内容动态生成。

---

## 4. 作品总表

合并文件：

```text
scripts/merge_all_videos.py
```

输出：

```text
all_videos.xlsx
```

主要规则：

1. 读取所有 `merged-*.xlsx`；
2. 每个合并文件读取第一行；
3. 按 `作品ID` 去重；
4. 保留修改时间最新的记录；
5. 按发布日期排序；
6. 空的数值字段补为 `0`；
7. 百分比字段空值补为 `0%`。

基础列为：

```text
作品ID
标题
发布日期
```

作品 ID 必须按文本处理，避免 Excel 或 pandas 将长 ID 转成科学计数法。

---

## 5. 四份 Excel 的结构

### 5.1 `douyin_accounts.xlsx`

一行一个账号，保存相对稳定的账号资料。

| 字段 | 说明 |
|---|---|
| `account_id` | 本地账号主键 |
| `platform` | 固定为 `douyin` |
| `platform_account_id` | 抖音账号 ID |
| `account_name` | 账号名称 |
| `profile_url` | 账号主页地址 |
| `first_seen_at` | 首次发现时间 |
| `last_seen_at` | 最近发现时间 |

建议唯一键：`platform + platform_account_id`。不要使用账号昵称作为唯一 ID，因为昵称可能修改。

### 5.2 `douyin_account_metric_snapshots.xlsx`

一行表示账号在某次采集时的指标。

| 字段 | 说明 |
|---|---|
| `account_id` | 关联账号表 |
| `captured_at` | 指标采集时间 |
| `followers` | 粉丝数 |
| `following` | 关注数 |
| `total_likes` | 累计获赞数 |
| `works_count` | 作品数量 |
| `period_start` | 统计周期开始日期 |
| `period_end` | 统计周期结束日期 |
| `source_page` | 指标来源页面 |

建议唯一键：`account_id + captured_at + period_start + period_end`。累计值与周期值要区分。

### 5.3 `douyin_videos.xlsx`

一行一个作品，保存作品基本信息。

| 字段 | 说明 |
|---|---|
| `account_id` | 所属账号 |
| `video_id` | 作品 ID |
| `title` | 标题 |
| `publish_at` | 发布时间 |
| `content_type` | 内容类型，通常为 `video` |
| `video_url` | 作品链接 |
| `first_seen_at` | 首次发现时间 |
| `last_seen_at` | 最近发现时间 |

建议唯一键：`account_id + video_id`。作品 ID 始终按字符串保存。

### 5.4 `douyin_video_metric_snapshots.xlsx`

一行表示一个作品在某次采集时的指标。

| 字段 | 说明 |
|---|---|
| `account_id` | 所属账号 |
| `video_id` | 作品 ID |
| `captured_at` | 指标采集时间 |
| `metric_scope` | `lifetime` 或 `period` |
| `period_start` | 周期开始日期 |
| `period_end` | 周期结束日期 |
| `exposure` | 曝光量 |
| `plays` | 播放量 |
| `likes` | 点赞量 |
| `favorites` | 收藏量 |
| `comments` | 评论量 |
| `shares` | 分享量 |
| `follows_gained` | 涨粉量 |
| `avg_watch_seconds` | 平均观看时长 |
| `completion_rate` | 完播率 |
| `cover_ctr` | 封面点击率 |
| `raw_metrics_json` | 未映射的原始字段 |

建议唯一键：`account_id + video_id + captured_at + metric_scope + period_start + period_end`。后台没有提供的字段应为空，而不是填造零值。

---

## 6. 四张表的关联关系

```text
douyin_accounts.account_id
  |
  +-- douyin_account_metric_snapshots.account_id
  |
  +-- douyin_videos.account_id
          |
          +-- douyin_video_metric_snapshots.account_id
              douyin_video_metric_snapshots.video_id
```

关系如下：

- 一个账号有多条账号指标快照；
- 一个账号有多条作品记录；
- 一个作品有多条作品指标快照；
- `account_id` 是应用生成的内部键，不是抖音账号 ID；
- `captured_at` 用于保留快照历史，不需要批次表才能画趋势。

---

## 7. 建议的数据流水线

```text
启动 Playwright
  -> 用户登录抖音创作者中心
  -> 读取账号资料
  -> 读取账号指标
  -> 扫描作品列表
  -> 更新作品基本信息
  -> 逐条打开作品详情
  -> 导出总览和流量分析
  -> 合并单作品数据
  -> 写入作品指标快照
  -> 生成四份 Excel
```

伪代码：

```javascript
const capturedAt = new Date().toISOString();

const account = await collectAccountProfile(page);
upsertAccount(account);

const accountMetrics = await collectAccountMetrics(page);
appendAccountMetricSnapshot({
  ...accountMetrics,
  account_id: account.account_id,
  captured_at: capturedAt,
});

const works = await collectWorkList(page);

for (const work of works) {
  upsertVideo({
    account_id: account.account_id,
    video_id: work.id,
    title: work.title,
    publish_at: work.publishDate,
  });

  const files = await exportWorkFromDetailPage(work);
  const mergedMetrics = await mergeAndNormalizeWorkFiles(files);

  appendVideoMetricSnapshot({
    ...mergedMetrics,
    account_id: account.account_id,
    video_id: work.id,
    captured_at: capturedAt,
  });
}

writeAccountsExcel();
writeAccountMetricSnapshotsExcel();
writeVideosExcel();
writeVideoMetricSnapshotsExcel();
```

---

## 8. 清洗规则

### ID

所有账号 ID、作品 ID 都按字符串处理。清理 Excel 产生的尾随 `.0` 时必须谨慎，只处理确定是格式污染的情况。

### 数值

建议支持：

```text
1,234       -> 1234
1.2万       -> 12000
2.5亿       -> 250000000
```

百分比应统一为 0–1 或 0–100，不能在同一列混用。

### 空值

后台未返回、无权限、不适用或采集失败的字段应保留为空，不要统一转换为 `0`。

### 日期和时区

建议：

```text
发布日期：YYYY-MM-DD
采集时间：ISO 8601，包含时区
```

例如：

```text
2026-12-08
2026-12-08T15:30:00+08:00
```

### 原始数据

建议在作品指标快照中保留 `raw_metrics_json`，存放暂时没有统一映射的后台字段，方便后续重新清洗。

---

## 9. Windows 实现建议

建议数据目录：

```text
%LOCALAPPDATA%\YourApp\Douyin\
```

目录结构：

```text
Douyin/
  profiles/
    douyin/
  downloads/
  exports/
  state/
  logs/
  douyin_accounts.xlsx
  douyin_account_metric_snapshots.xlsx
  douyin_videos.xlsx
  douyin_video_metric_snapshots.xlsx
```

现有脚本在选择 Python 命令时已有 Windows 判断：

```javascript
const DEFAULT_PYTHON_BIN =
  process.platform === 'win32' ? 'python' : 'python3';
```

Windows 版仍需检查 `.sh` 启动脚本、`.venv/bin/python` 路径、子进程启动、文件锁、浏览器 Profile 锁、Windows 路径分隔符，以及 Excel 被占用时的写入失败。

推荐开发顺序：

1. 只支持抖音；
2. 实现作品列表扫描；
3. 实现单条作品导出；
4. 实现单条作品清洗；
5. 实现作品快照；
6. 最后实现账号资料和账号指标；
7. 最后打包 Windows 安装程序。

---

## 10. 账号采集实现注意事项

现有抖音作品导出脚本没有明确提供账号指标采集器。新增账号采集前，需要先人工确认：

- 账���资料所在页面；
- 粉丝数、获赞数等实际字段；
- 指标是累计值还是周期值；
- 是否必须使用官方导出；
- 账号指标能否按账号历史保存；
- 页面是否提供稳定的账号 ID。

如果平台页面没有稳定的账号 ID，不要用账号名作为永久唯一键。应生成本地 `account_id`，同时保存后台可确认的账号标识或主页地址。

---

## 11. 验收标准

- 可以在本机浏览器完成抖音登录；
- 能读取作品列表；
- 能获取作品 ID、标题和发布日期；
- 能打开作品详情页；
- 能导出总览和流量分析文件；
- 能合并一条作品的多个 Excel；
- 能生成四份目标 Excel；
- 两次采集不会覆盖历史快照；
- 重复执行不会追加完全相同的快照；
- 账号 ID 和作品 ID 在不同文件之间一致；
- 后台没有提供的字段保持为空；
- 作品 ID 不会被 Excel 转成科学计数法；
- 采集失败不会伪装成数据为零；
- 不使用 `collection_runs`，但每条快照都有 `captured_at`。
