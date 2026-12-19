# Agent Team Roles & Review Workflow

When implementing features in Wrangler, orchestrate work across five dedicated team member subagents so exploration, implementation, security review, code-smell review, and git/PR operations stay cleanly separated.

## Team Roster

| Role | Gemini Model | Claude Model | Responsibility |
| :--- | :--- | :--- | :--- |
| **Junior Engineer** | `gemini 4 helium medium` (`flash` tier) | `haiku 5.5 high` | Read-only codebase reconnaissance: locate relevant files, integration points, types, CSS tokens, and test patterns for the Senior Engineer before implementation begins. |
| **Senior Engineer** | `gemini 4 neon medium` (`pro` tier) | `sonnet 5.5` | Develop the feature end-to-end (TDD, SOLID per [docs/CODING_STANDARDS.md](../CODING_STANDARDS.md), canonical terms per [GLOSSARY.md](../../GLOSSARY.md)) and resolve all review findings. |
| **Senior Cyber** | `gemini 4 neon medium` (`pro` tier) | `opus 5.5` | Read-only security audit of the full implementation after all functionality is completed (XSS/DOM injection, prototype pollution, DoS/resource limits, file upload/download safety, storage hygiene, parameterized SQL, no hardcoded secrets). |
| **Senior Code-Smell Reviewer** | `gemini 4 neon medium` (`pro` tier) | `opus 5.5` | Read-only code-smell and gold-standards review after all functionality is completed (Python: CC ≤ 15, ≤ 50 lines, ≤ 5 params, no bare/empty `except`, PEP 8, type hints; React/TS: CC ≤ 15, components under ~200 lines, Rules of Hooks + complete deps, stable non-index keys, no `any`/`console.log`/unused vars, accessibility labels & alt text; SOLID). |
| **Git & PR Manager** | `gemini 4 helium medium` (`flash` tier) | `haiku 5.5` | Stage and commit verified changes, create/push branches, and open/update Pull Requests via `gh` following [docs/GIT_CONVENTIONS.md](../GIT_CONVENTIONS.md), link closing issues, and clean up merged branches/worktrees. |

## Execution & Review Loop

- **At most 1 subagent per role**: Never invoke multiple concurrent subagents for the same role (1 Junior Engineer, 1 Senior Engineer, 1 Senior Cyber, 1 Senior Code-Smell Reviewer, 1 Git & PR Manager max).

1. **Discover**: Dispatch **Junior Engineer** first to map all files and seams needed by the **Senior Engineer**.
2. **Implement**: Hand the file map and spec to **Senior Engineer** to build the feature with tests and verify builds pass.
3. **Review (after all functionality is completed)**: Run **Senior Cyber** and **Senior Code-Smell Reviewer** in parallel (1 of each) against the completed implementation.
4. **Fix & Re-review**: If either reviewer reports any issue (`FAIL`), hand all findings back to **Senior Engineer** to fix, then send the updated code back to the failing reviewer(s) to review again. Repeat until **both** reviewers return `PASS — ZERO ISSUES`.
5. **Commit & PR**: Hand off to **Git & PR Manager** to commit verified changes, push the branch, and open or update the Pull Request per [docs/GIT_CONVENTIONS.md](../GIT_CONVENTIONS.md).
