# 사업계획서 오케스트레이션 워커

2026-10-28에 확인한 기동 정본이다. 모델 이름이나 기동 방법이 바뀌면 이 파일만 고친다.

상태(2026-12-02): 작업본 `02_과제/정부지원_사업계획서_제출용_별첨1_refac_bid_box_v41.docx` · 제출 기준 v17 · 쪽수 count_pages.sh로 v26~v33은 12쪽, v34~v41은 13쪽 · 다음 파일 v42 · 쉬운 말 명세(`.agents/skills/bizplan-writing/references/plain.md`) 전 장 1차 적용 · 근로조건은 사회적 가치로 쓰지 않음(v29) · RAG·LightGBM 명시(v30) · 문제 인식 외부 근거(v31·개요표 v32) · v32 독립 리뷰 반영(v33) · 수집·다시 배움 표(v34) · 2025년 조달 통계(v35) · 학력 미기재(v36) · 작업 메모·부정 반복 정리(v37) · 경구형 제목 정리(v38) · 소제목·출처 날짜(v39) · TAM 출처 날짜(v40) · 워커 3명 조사 반영(v41) · 검토용 구글 문서는 v40(2026-12-01, v41 미반영) · 피치덱 v30 · 검토용 구글 슬라이드는 v30(2026-11-24) · Word 확인 전 내용을 더 빼지 않음

정본은 `AGENTS.md` 「현재 사업계획서」 상태 표다. 이 줄과 그 표가 다르면 그 표를 따른다. 인수인계는 `prompts/handoff_20261102.md`다. 코디네이터 Run은 `run_4aa7ff0a34ed`다. v25 읽기 전용 리뷰는 끝났고 v26에서 처리했다. 작업본은 위 상태 줄의 v34다.

이 폴더는 git 저장소다. 원격은 `https://github.com/kwanbum217/start_up.git`의 `main`이다. 워커는 그래도 현재 폴더에 둔다. `--worktree current`를 쓴다. 자식 워크트리에만 고치면 원격 동기화에서 빠진다. 커밋과 푸시의 정본은 `AGENTS.md`의 「원격 동기화」와 `.grok/skills/git-sync/SKILL.md`다.

## 풀

| 슬롯 | Orca `--agent` | 모델 ID | effort | 확인 |
|---|---|---|---|---|
| opencode | `opencode` | `opencode/deepseek-v4.1-flash-free` | 지정하지 않음 | `opencode models`에 있음 |
| codex | `codex` | `gpt-6-luna` | 지정하지 않음. 카탈로그 기본값은 medium | `~/.codex/models_cache.json` slug. 지원 effort는 low, medium, high, xhigh, max. `~/.codex/config.toml` 기본 모델은 `gpt-5.6-luna`라서 기동 때 모델을 빼면 luna 6이 아니다 |
| antigravity | `antigravity` | `gemini-3.8-flash-medium` | ID에 포함 | `agy models`의 Flash는 high, medium, low 세 ID다. 사용자가 단계만 말했으므로 medium을 기본으로 둔다. high는 `gemini-3.8-flash-high`, low는 `gemini-3.8-flash-low`. 2026-10-28에 토큰이 소진됐다. 다시 있다고 말하기 전에는 새 작성 워커로 띄우지 않는다. 진행 중이던 v17 작성은 qwen Nemotron 3 Ultra로 바꿨다 |
| qwen | Orca 에이전트 ID 없음 | `nvidia/nemotron-3-ultra-550b-a55b:free` | max | qwen 표시 이름은 `NVIDIA: Nemotron 3 Ultra (free)`. `~/.qwen/settings.json`의 `model.name`과 `model.reasoningEffort`가 이 값이다. CLI에 effort 플래그는 없다 |
| cmd-deepseek | 터미널 선생성(`command-code`는 `--model` 미지원) | `deepseek/deepseek-v4.1-flash` | 지정하지 않음. 화면 표시는 max | Command Code v1.88.2 `cmd --list-models`에 있음. 2026-10-29 화면에서 `deepseek-v4.1-flash-(latest) with max effort` 확인 |
| cmd-glm | 터미널 선생성 | `z-ai/glm-5.3-flash` | 지정하지 않음. 화면 표시는 high | `cmd --list-models`에 있음. 2026-10-29 화면에서 `glm-5.3-flash with high effort` 확인 |

`orca agent launch --agent qwen`은 `Unknown TUI agent "qwen"`이다. qwen만 터미널을 먼저 만들고 `worker-start --terminal`로 붙인다.

cmd(Command Code)는 Orca 에이전트 ID `command-code`가 있지만, `worker-start --model`은 이 에이전트에 모델을 넘기지 않는다(자체 설정 모델로 뜸). 그래서 cmd 두 슬롯도 qwen처럼 터미널을 먼저 만들고 붙인다.

2026-10-29 사용자 지정: 작성·리뷰 워커는 cmd 두 슬롯(DeepSeek v4.1 Flash, GLM 5.3 Flash)으로 돌리고, Claude가 코디네이터를 맡는다. 웨이브마다 한쪽이 작성, 다른 쪽이 리뷰다.

병렬이 필요하면 같은 슬롯을 터미널 여러 개로 띄워도 된다(2026-10-29에 DeepSeek v4.1 Flash를 두 대 동시에 씀). 이때도 제출 docx를 고치는 워커는 한 명이고, 나머지는 `02_과제/v18_초안/` 같은 초안 md만 쓴다. 초안은 「위치 / 지우는 원문 / 넣는 내용 / 숫자 근거 / 분량」 형식으로 받고 `scripts/docx/check_draft.py`로 점검한다.

## 배정

한 웨이브에서 제출 docx를 고치는 워커는 한 명이다. 리뷰 워커는 그 작성 워커와 다른 에이전트이고, 파일을 고치지 않는다. 누가 작성인지는 웨이브마다 이 풀에서 고른다. 같은 docx를 두 워커가 동시에 수정하지 않는다.

작성 워커는 `AGENTS.md`의 백업, 새 버전, 명사 종결, 확인된 숫자만 쓴다. `02_과제/양식_원본`은 수정하지 않는다. 리뷰 워커의 완료 보고는 발견 사항이다. 고칠 일은 다음 작성 워커에게 넘긴다.

## 기동

작성·리뷰의 기본은 아래 cmd 두 슬롯이다. opencode, codex, antigravity, qwen은 2026-10-29 이후 기본으로 띄우지 않는다. 그 슬롯의 명령은 이 절 끝 「보류 슬롯」에 둔다.

cmd:

```text
orca terminal create --worktree current --title "cmd deepseek v4.1 flash" --command "cmd -t --skip-onboarding -m deepseek/deepseek-v4.1-flash --yolo" --json
orca terminal create --worktree current --title "cmd glm 5.3 flash" --command "cmd -t --skip-onboarding -m z-ai/glm-5.3-flash --yolo" --json
```

Claude Code 코디네이터가 yolo 터미널을 만들려면 이 폴더의 `.claude/settings.local.json`에 `Bash(orca terminal create:*)`, `Bash(orca orchestration:*)` 허용 규칙이 있어야 한다(2026-10-31 사용자 허용, 없으면 자동 모드가 「Create Unsafe Agents」로 막는다). `worker-start --terminal`은 한 번에 하나씩 실행한다. 2026-10-31에 한 셸 루프로 셋을 연달아 붙였을 때 첫 시도가 모두 실패했고, 하나씩 다시 붙이자 성공했다.

`orca terminal read --terminal <handle> --screen`에서 두 줄을 확인한 뒤에만 `worker-start --task <task_id> --terminal <handle> --worktree current --json`으로 붙인다. 하나라도 다르면 그 터미널에 작업을 넣지 않는다.
- `# models:` 줄이 지정 모델이다.
- 아래 상태 줄이 `permission bypass on`이다.

기동할 때 같이 지킬 것:
- `worker-start --terminal`은 한 번에 하나. 한 셸에서 여러 개를 붙이지 않는다.
- 꼭 들어갈 지시는 스펙에 넣는다. 진행 중 워커에 `orchestration send`로 보낸 지시는 워커가 확인하기 전에 끝나면 반영되지 않는다.
- PDF와 docx는 `pdftotext`와 `04_참고자료/_추출/*.txt`로 읽는다. 이미지로 읽지 않는다.
- 쪽수는 `zsh scripts/docx/count_pages.sh`만 기록한다. LibreOffice를 그냥 변환해 센 쪽수와 구글 PDF 쪽수는 제출 판정에 쓰지 않는다.
- 워커는 커밋·푸시하지 않는다. `git commit --no-verify`도 쓰지 않는다. 커밋은 회수 뒤 코디네이터가 `python3 -I scripts/docx/check_push_scope.py`를 통과시킨 뒤에 한다.

### cmd 권한 모드: yolo (2026-10-29 사용자 지정)

cmd 워커는 항상 `--yolo`(`--dangerously-skip-permissions`와 같음)로 띄운다. 승인 창 때문에 워커가 멈추지 않게 하려는 것이다.
- 배경: `accept-edits`로 띄웠을 때 워커가 `orca orchestration send`, `check` 같은 셸 명령마다 승인 창에서 멈췄다. 코디네이터(Claude)가 다른 에이전트의 승인 창을 대신 누르는 것은 Claude Code 자동 모드가 막는다(`Self-Modification`). 그래서 사람이 누를 때까지 작업이 서 있었다.
- yolo는 셸 명령과 파일 수정을 묻지 않고 실행한다. 그래서 안전장치는 작업 스펙과 이 파일의 규칙이 맡는다. 스펙마다 Target, Ownership(고칠 수 있는 파일), 금지 범위를 적는다. 셸 명령이 필요 없는 일은 「셸 명령을 쓰지 않는다」고 적는다.
- 금지는 yolo에서도 그대로다. `02_과제/양식_원본` 수정, 백업 없이 제출 docx 덮어쓰기, `git push`·커밋(커밋과 푸시는 코디네이터가 회수 뒤에 한다), 파일 삭제, `orca terminal close`·`worktree rm`, `slack-admin` 같은 외부 발신 도구, 제품 저장소 `refac_bid_box` 수정은 하지 않는다.
- 이미 `accept-edits`로 뜬 cmd 워커는 승인 창을 누르지 말고 다시 띄운다. 절차: `worker-stop --dispatch <id>` → `stop_unknown`이면(외부 터미널) `orca terminal close --terminal <handle>`로 그 워커 터미널만 닫고 `ptyKilled: true`를 확인 → `worker-stop`을 다시 실행해 `failed`로 정리됐는지 확인 → yolo 터미널 생성·확인 → `worker-start --task <task_id> --retry-of <dispatch_id> --terminal <새 handle> --worktree current --json`.
- 코디네이터는 워커 화면을 주기적으로 읽어 위 금지 범위를 벗어난 명령이 없는지 본다. 벗어났으면 `terminal send --interrupt`로 멈추고 사용자에게 알린다.

### 보류 슬롯

2026-10-29 이후 작성·리뷰의 기본이 아니다. 사용자가 그 슬롯을 다시 쓰라고 말하기 전에 띄우지 않는다. antigravity는 2026-10-28에 토큰이 소진됐다. `--model`은 사용자가 이 풀로 지정했으므로 그때는 매번 넣는다. effort는 사용자가 그 슬롯에 말한 때만 넣는다. 지금은 qwen의 max뿐이다.

```text
orca orchestration worker-start --task <task_id> --worktree current --agent opencode --model opencode/deepseek-v4.1-flash-free --json
orca orchestration worker-start --task <task_id> --worktree current --agent codex --model gpt-6-luna --json
orca orchestration worker-start --task <task_id> --worktree current --agent antigravity --model gemini-3.8-flash-medium --json
```

영수증의 `launch.requested`와 `launch.effective`가 다를 수 있다. 실제로 뜬 모델은 `launch.effective`다. OpenCode가 폴더 작업실에서 `--model`을 거부하면 그 영수증의 `failedStage`를 보고, 복구 안내를 따른다. 같은 명령으로 다시 띄우지 않는다.

qwen은 Orca 에이전트 ID가 없다. 터미널을 먼저 만들고 `worker-start --terminal`로 붙인다. `orca agent launch --agent qwen`은 `Unknown TUI agent "qwen"`이다.

```text
orca terminal create --worktree current --title "qwen nemotron ultra free" --command "qwen -m nvidia/nemotron-3-ultra-550b-a55b:free" --json
orca orchestration worker-start --task <task_id> --terminal <handle> --worktree current --json
```

화면의 모델이 `nvidia/nemotron-3-ultra-550b-a55b:free`이고 effort가 max인 뒤에만 붙인다. 다르면 그 터미널에 작업을 넣지 않는다. `~/.qwen/settings.json`은 이 작업에서 고치지 않는다.

## 회수

워커가 맡은 일이 수락되면 그 워커의 작업실을 회수한다. 결과 파일이 프로젝트 폴더에 있는 것을 확인한 뒤에만 한다. 제출 docx, 백업, `02_과제/양식_원본`은 회수 대상이 아니다.

1. 수락된 Dispatch는 `orca orchestration worker-release --dispatch <dispatch_id> --json`으로 닫는다. 출력은 아카이브에 남는다. 같은 터미널에 바로 이을 작업이 있을 때만 release 대신 그 터미널을 재사용한다.
2. 회수 목록은 `orca orchestration worker-list --run run_4aa7ff0a34ed --terminal-state reclaimable --json`이다. 이 목록의 `nextAction`이 release이면 그 명령으로 닫는다. 목록이 비어도 웨이브가 끝난 것은 아니다. 같은 Run의 워커 터미널이 아직 연결되어 있으면 그것까지 닫아야 한다. `orca terminal close --worktree current --all`은 코디네이터까지 닫으므로 쓰지 않는다.
3. 미리 만든 터미널에 `worker-start --terminal`로 붙인 경우 `worker-release`가 `retained`, 이유 `external_terminal`로 끝나고 프로세스는 그대로일 수 있다. 사용자가 그 터미널을 가져간 것이 아니고 이을 작업도 없으면 `orca terminal close --terminal <handle>`로 그 터미널만 닫는다. `ptyKilled`가 false이면 같은 핸들로 한 번 더 닫고, 터미널 목록에서 빠졌는지 확인한다. 사용자가 가져가 `user_takeover`로 남은 터미널은 닫지 않는다. 코디네이터 터미널도 닫지 않는다.
4. 워커는 `--worktree current`다. 이 경로는 프로젝트 폴더 자체이므로 `orca worktree rm --worktree current`를 하지 않는다. 회수 단계에서는 커밋하거나 푸시하지 않는다.
5. 자식 워크트리를 만들어 작업한 경우에만, 결과 파일이 `02_과제`에 복사된 뒤 그 자식만 `orca worktree rm --worktree <자식 선택자> --json`으로 제거한다. `refac_bid_box`의 main 워크트리와 이 프로젝트 폴더는 제거하지 않는다. `worktree rm`은 체크아웃 브랜치 삭제를 시도하므로 대상 경로를 출력으로 확인한 뒤에만 실행한다.
