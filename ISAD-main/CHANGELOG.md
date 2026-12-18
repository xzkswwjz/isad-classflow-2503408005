# CHANGELOG

> 项目：ClassFlow 课堂互动系统优化（期末上机）
> 学生：`王思怡`　`2503408005`
> 说明：每条记录包含 **改动文件 / 改动原因 / 验证命令与结果** 三要素。

---

## [2026-12-18] A6 课堂数据包导出（过程化数据入仓）

### 改动文件

| 文件 | 变更 |
| --- | --- |
| `ISAD-main/classflow.js` | 新增 `hashSid()` `classroomPack()` `exportClassroomPack()`；名单页底部加「导出课堂数据包」按钮；导出 `hashSid` / `classroomPack` 供测试 |
| `ISAD-main/05-实施成果/test-a1.js` | 新增 T8（4 项）：脱敏哈希一致性、差异性、格式、不含原学号 |
| `data/` | 新增 `README.md`（字段口径与隐私规范）+ `classroom-pack-2026-12-18-ISAD-demo.json`（演示数据） |
| `02` `04` `06` `改动说明.md` `证据清单.md` | 同步 FR-15 / UC-16 / RTM、1.6.1、TC-F-012、A6 说明 |

### 改动原因

- 加分项「过程化课堂数据完整入仓」（+3）：名单 / 弹幕 / 题目 / 答卷全部以可读文本进 `data/`；
- 隐私：学号加盐哈希、不采集联系方式；
- 可追溯：文件名带日期与课堂号；`schema` 版本化；重复导出加序号不覆盖。

### 验证命令与结果

```text
node --check classflow.js → exit 0
node test-a1.js          → 43 passed / 0 failed
```

### 已知遗留

- `data/` 中的 demo 为演示数据；真实课堂导出需测试课堂号，演示当天补一次；
- 导出仍需人工提交（不自动 commit，见 `01` W4）。

---

## [2026-12-18] A5 公平考核增强（加分项）

### 改动文件

| 文件 | 变更 |
| --- | --- |
| `ISAD-main/classflow.js` | 新增 `fnv1a()` `todayKey()` `seededOrder()` `currentRoom()` `maskSid()` `answeredStore()` `answeredOf()` `isAnswered()` `markAnswered()` `buildInsight()` `randomPick()` `paintQuestion()`；改 `showIncomingQuestion()`（防重答守卫）、`renderStats()`（有效作答分母 + 学情提示）、`openRoster()`（随机点名入口）、`wireFoot()`（`pick` 分支）、样式（学情/点名/焦点可见/480px 触控目标） |
| `ISAD-main/classflow-cloud.js` | 未改 |
| `ISAD-main/05-实施成果/test-a1.js` | 新增 T5(4) / T6(5) / T7(3) 共 12 项断言；localStorage stub 改为内存实现 |
| `ISAD-main/05-实施成果/改动说明.md` | 新增 §三·五 A5 说明 |
| `ISAD-main/06-测试报告.md` | 新增 A5 用例与执行记录 | 

### 改动原因

- 加分项「完成第 3 项改进」+「公平性或智能性机制」（考题 4.6，方向 2）：
  - 可复现随机点名：种子 `课堂号|日期`，确定性洗牌，任何人可复算；
  - 防重复作答：提交后本地锁定 + 提示；
  - 学情提示：按正确率/错选分布给讲评建议。
- 顺带修正正确率口径：分母由"总行数"改为"有效作答数"，与 `04-详细设计` §4.4 一致。

### 验证命令与结果

```text
node --check classflow.js → exit 0
node test-a1.js          → 39 passed / 0 failed（原 27 + 新增 12）
```

### 已知遗留

- 防重答的**服务端硬约束**（唯一索引 `uq_cf_answers_once`）仍是设计稿，本期禁写生产库；本地守卫可被清缓存绕过，属残余风险。
- UI 截图（随机点名结果、已作答锁定态、学情提示、375px）待补，存 `05-实施成果/evidence/`。

---

## [2026-12-11] A1 名单导入校验 + A4 答题统计增强

### 改动文件

| 文件 | 变更 |
| --- | --- |
| `ISAD-main/classflow.js` | 重写 4 个函数：`renderPreview()`、`confirmImport()`、`showImportSuccess()`、`showStats()`；新增 9 个辅助函数（`isSidValid` / `lineNoOf` / `readMapping` / `analyzeRows` / `codeList` / `ensurePreviewStyles` / `downloadText` / `csvCell` / `correctIndexOf` / `renderStats` / `exportStatsCsv`） |
| `ISAD-main/classflow-cloud.js` | 新增 `fetchQuestionKey(questionId)` 并导出；**`fetchQuestions()` 的 select 保持不变**（不把答案下发给学生） |
| `ISAD-main/05-实施成果/` | 新增：`classflow.js`、`classflow-cloud.js`（副本）、`test-a1.js`、`改动说明.md`、`证据清单.md` |
| `01`–`04`、`06`、`07`、`08` | 文档（见各文件） |

### 改动原因

- **A1（对应痛点 P1）**：v1.0 `parseRosterText()` 无任何校验，重复学号被 `if(sid && seen[sid]) return;` **静默丢弃**，缺学号时用 `"—N"` **伪造**，且无成功/跳过汇总 → 脏数据直接入库。
- **A4（对应痛点 P2）**：v1.0 `showStats()` 将选项数写死为 4（`var counts = [0,0,0,0]`），无正确率、无导出、无空状态。
- **缺陷 DEF-01**：`publishQuestion()` 写入 `answer_index`，但 `fetchQuestions()` 的 select 里**没有**该字段 → 正确率无从计算。修复方式为新增 `fetchQuestionKey()`（单独查询，不扩大答案暴露面）。

### 验证命令与结果

```text
node --check classflow.js        → exit 0
node --check classflow-cloud.js  → exit 0
node test-a1.js                  → 27 passed / 0 failed（当时；A5 后 39 passed）
```

- 函数清单对比：原版 70 个函数全部保留，新增 12 个（70 → 82）
- cloud 层逐行比对：原版 0 行丢失，仅新增
- 人工验证：7 行混合脏数据 → 可导入 2（含自动修正 1）/ 跳过 5（`evidence/01`、`02`）

### 已知遗留

- **DEF-04**：教师身份仍为前端明文比对（本期 W1，不改造）；方案与残余风险见 `04-详细设计.md` §4.2 / §4.3。
- 统计中的 `answer_index` 依赖云端表存在该列；若为 NULL，界面降级显示"该题未设置正确答案"。

---

## [2026-12-11] 导入 ClassFlow v1.0 基线

- 来源：教师发放的 `ISAD-main` 仓库副本（`chore: 导入 ClassFlow v1.0 基线（教师发放版本）`）。
- 未做任何修改，仅作为 `git diff` 的对照基线与回滚目标。
