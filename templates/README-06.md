# 06장 예제 파일

책 06장에서 만든 Skill, 보조 에이전트, Hook 파일입니다. 책의 프롬프트로 Claude Code가 실제로 작성한 내용입니다.

| 폴더 | 내용 | 놓는 곳 | 책의 위치 |
|---|---|---|---|
| `skills/monthly-close` | 매출 마감 절차 Skill | 작업 폴더의 `.claude/skills/monthly-close/SKILL.md` | 06-2 |
| `agents` | 결과 검증 담당 보조 에이전트 | 작업 폴더의 `.claude/agents/result-checker.md` | 06-4 |
| `hooks` | 프로그램 파일을 고치면 기준값 검사를 실행하는 Hook | `settings.json` 은 `.claude/settings.json`, 스크립트는 `.claude/hooks/` | 06-5 |

## 쓰기 전에

- 이 파일들은 프로젝트 2(`02-excel-automation`)의 `매출취합` 폴더에 맞춰 만들어졌습니다. 프로그램 파일 이름과 시트 이름이 다르면 그대로는 동작하지 않습니다.
- `.claude` 폴더의 파일은 Claude Code의 동작을 바꿉니다. 복사해 넣기 전에 내용을 읽어 보세요. 특히 `hooks` 폴더의 스크립트는 Claude Code가 파일을 고칠 때마다 묻지 않고 실행됩니다.
- Hook 설정은 Windows에서 Git Bash가 설치된 PC를 기준으로 만들어졌습니다.
- 보조 에이전트 파일의 머리말에서 description이 따옴표로 시작하고 따옴표가 중간에 닫히면(예: `description: "결과" 폴더의 ...`) 형식이 깨져 에이전트가 등록되지 않습니다. 오류 메시지도 나오지 않습니다. 이 저장소의 파일은 그 부분을 고친 것입니다. description은 따옴표로 시작하지 않게 쓰면 안전합니다.
- 넣은 뒤에는 Claude Code를 다시 시작하고, `/skills` 와 `/hooks` 로 인식되었는지 확인합니다.
