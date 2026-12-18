# CHANGELOG

> 项目：ClassFlow 课堂互动系统优化（期末上机）
> 学生：`王思怡`　`2503408005`
> 说明：每条记录包含 **改动文件 / 改动原因 / 验证命令与结果** 三要素。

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
node test-a1.js                  → 27 passed / 0 failed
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
