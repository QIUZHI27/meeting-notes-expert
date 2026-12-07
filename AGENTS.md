# 项目规则 · meeting-notes-expert

通用规则见全局 `~/.zcode/AGENTS.md`。

## 共享规则（与 av-to-transcript-and-minutes 逐字一致，权威源在本仓）

<!-- SHARED-RULES:BEGIN -->

**本节是两仓共用的规则，逐字一致。权威源在 meeting-notes-expert 仓；改规则只改这里，
再到 av-to-transcript-and-minutes 跑 `python scripts/check_shared_rules.py --fix` 同步过去。**

### 分支与 PR（不直接推 main）

1. 从最新 `main` 建分支：`feat/` `fix/` `refactor/` + 简短描述。
2. 本地提交，跑门禁（见下），全绿才可推。
3. 推分支 → `gh pr create --base main`。
4. 等 CI 或本地等价检查全绿后再合。

`gh pr merge --delete-branch` 在本账号下不生效（已踩三次），合并后须手工
`git push origin --delete <分支>`，并用 `git ls-remote --heads origin` 核对远端分支确实消失。

### 提交前门禁

**判据统一，命令按仓不同**：改动类型决定跑哪一组，全部 exit 0 才算可提。

| 改了什么 | 必须跑 |
| --- | --- |
| 任何 Python 文件 | `python -m py_compile <改动的文件>` |
| 纪要技能（在 meeting-notes-expert 仓跑） | `python tests/test_all.py` + `python scripts/validate_minutes.py --selftest` |
| 管线或 tools/（在 av-to-transcript-and-minutes 仓跑） | `python tests/test_tools_units.py` + 相关脚本的 `--selftest` |
| 识别参数或转写逻辑 | 另跑 `python tests/test_quality_baseline.py`，对照 DER ≤ 0.25 / CER ≤ 0.30 |
| 出稿版式判据（references/formatting.md 的 profile 或出稿链） | 另在 `article-format` 技能目录跑 `python scripts/run_profile_regression.py` |

**不许把「部分通过」说成通过**：某项因环境缺依赖失败（如本机无 demucs、无 GPU），
要在交付说明里写明是哪一项、为什么、以及改动前后是否同样失败，不能略过不提。

### 版本与变更记录

**有版本号就有一致性约束**，按各仓的载体执行：

| 仓 | 版本载体 | 变更记录 |
| --- | --- | --- |
| meeting-notes-expert | `SKILL.md` front-matter `version` | `CHANGELOG.md` 首条版本号必须与其一致 |
| av-to-transcript-and-minutes | `pyproject.toml` 的 `version` | `memory/agent-log.md`（本机，不入库） |

改口径、加章节、改出稿链、改缓存键这类**会改变产物的改动**必须升版本并写变更记录，
记录含三样：动因（为什么改）、改动（改了什么）、验证（跑了什么、结果如何）。
纯注释、纯文档措辞、纯测试补充不升版本。

### 技能副本同步（仅当改的是纪要技能）

权威源是**独立仓库** `meeting-notes-expert`，实际生效的是 `~/.zcode/skills/meeting-notes-expert`。
只改用户级副本会导致下次重装丢失改动；只改本仓而不同步，本机行为不变。

下列命令都在 **av-to-transcript-and-minutes** 仓里跑（它持有这两个检查脚本）：

```bash
python scripts/check_skill_sync.py            # 技能独立仓库 ↔ 用户级安装，不一致 exit 1
python scripts/check_skill_sync.py --fix      # 用独立仓库版覆盖用户级
python scripts/check_shared_rules.py          # 两仓 AGENTS.md 共享段逐字比对
python scripts/check_shared_rules.py --fix    # 用技能仓版覆盖管线仓共享段
```

两个脚本的跨仓比对在 CI 里会自动 SKIP（只签出单仓），所以**本地门禁必须跑**。

**版本反超保护**：用户级版本比独立仓库新时 `--fix` 会被拒绝，不会被降级覆盖。
历史上出过用户级长期停在 v1.8.1 未被发现的事故，所以这一项要机检，不靠记忆。

### 禁止入库

真实会议原文、纪要成品、录音、`hotwords.txt` / `replace_dict.txt` 类业务词表、
含本机盘符路径的接续记录，一律不入库。样例用脱敏构造的 fixture。

<!-- SHARED-RULES:END -->

## 核心资产

| 资产 | 位置 | 说明 |
|---|---|---|
| 技能主文件 | `SKILL.md` | 提炼口径、章节取舍、质量自检、工作流程 |
| 章节白名单 | `references/sections.json` | 六类骨架的必需/条件/可选章节单一真相源，校验与导出共用 |
| 出稿链细则 | `references/formatting.md` | profile 自选判据、docx 生成、四层验证 |
| 分工提取口径 | `references/extraction.md` | 行动项 / 软承诺 / 孤儿 / 开放问题的判别，叙述句写法 |
| 校验器 | `scripts/validate_minutes.py` | 结构校验、结构化导出、跨会索引；带 `--selftest` |
| 表格版式 | `scripts/fix_minutes_docx.py` | 固定列宽、跨页断行、表头重复（无表稿零操作） |
| 全量回归 | `tests/test_all.py` | 87 项，六类骨架 / 编码 / 编号 / 导出 / 索引 |

## 本仓门禁细节（通用判据见「共享规则」）

改技能内容后必跑，全部 exit 0 才算可提：

```
python -m py_compile scripts/*.py
python tests/test_all.py
python scripts/validate_minutes.py --selftest
```

改动 `references/formatting.md` 的 profile 判据或出稿链时，另需在本机 `article-format` 技能目录跑：

```
python scripts/run_profile_regression.py
```

改完本仓还要同步到用户级安装，并在主仓（`av-to-transcript-and-minutes`）复核两处一致：

```
python <主仓>/scripts/check_skill_sync.py --fix
python <主仓>/scripts/check_skill_sync.py
python <主仓>/scripts/check_shared_rules.py
```

## 文档

- 用法与触发场景：`README.md`
- 版本历史：`CHANGELOG.md`
