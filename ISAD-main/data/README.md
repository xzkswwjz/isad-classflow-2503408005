# data/ — 过程化课堂数据入仓规范

> 对应考题方向 1「把课堂上产生的数据以 JSON / CSV 等文本形式纳入仓库管理」与加分项「过程化课堂数据完整入仓」。
> 所有文件均为**文本**、可 diff、可追溯；**不含真实学号**。

## 1. 怎么生成

1. 打开教材页 → `CF` → **名单** → 底部 **「导出课堂数据包」**；
2. 浏览器下载 `classroom-pack-<日期>-<课堂号>.json`；
3. 放到本目录，提交：

```bash
git add data/
git commit -m "data: 2026-12-18 课堂数据包（名单/弹幕/题目/答卷）"
```

> 离线时只能导出名单；弹幕 / 题目 / 答卷需要云端（测试课堂号）。

## 2. 命名规则

```
classroom-pack-YYYY-MM-DD-<room>.json
```

同日重复导出加 `-2`、`-3`，**不覆盖**（保留过程证据）。日期用课堂日期，不是提交日期。

## 3. 字段口径（schema `classroom-pack.v1`）

### 顶层

| 字段 | 类型 | 说明 |
| --- | --- | --- |
| `schema` | string | 固定 `classroom-pack.v1`，用于演进与校验 |
| `exported_at` | string | ISO 8601 导出时间 |
| `room` | string | 课堂号 |
| `privacy` | string | 脱敏说明（见 §4） |
| `counts` | object | `{roster, danmaku, questions, answers}` 各类条数 |
| `roster[]` | array | 名单快照 |
| `danmaku[]` | array | 弹幕 |
| `questions[]` | array | 随堂题 |
| `answers[]` | array | 答卷 |

### roster[]（6 字段）

| 字段 | 类型 | 说明 |
| --- | --- | --- |
| `序号` | int | 连续编号 |
| `学号哈希` | string(8) | `FNV-1a(SALT \| 学号)` 取末 8 位十六进制；**不存原学号** |
| `姓名` | string | 课堂场景需要辨认 |
| `专业` | string | 空则为「未填写」 |
| `状态` | enum | 正常 / 请假 / 缺勤 / 迟到 / 早退 / 其他 |
| `备注` | string | ≤200 字，去除非必要个人信息 |

### danmaku[]

`{id, content, nickname, visible, created_at}`

### questions[]

`{id, stem, options(JSON 字符串), answer_index?, published, created_at}`

### answers[]

`{id, question_id, student, choice, created_at}`

## 4. 隐私处理

- **学号**：加盐哈希，不可反推；盐值写在 `classflow.js` 的 `SID_SALT`（课程固定盐，非密钥）；
- **姓名**：保留（教师需辨认）；如公开分发，可整体替换为匿名编号；
- **联系方式**：不采集、不导出；
- **备注**：导出前确认无手机号等个人信息；
- **样本**：本目录的 `classroom-pack-2026-12-18-ISAD-demo.json` 为**本地 mock 演示数据**，学号与姓名均为虚构。

## 5. 样本

- `classroom-pack-2026-12-18-ISAD-demo.json` — 演示数据，展示完整字段与结构（`note` 字段已标注 `demo`）。
