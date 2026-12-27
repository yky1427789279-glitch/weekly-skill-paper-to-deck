# Submission releases and repository freezing

The public `main` branch represents the version currently being submitted or evaluated. Development must not advance `main` while a submission's GitHub check is pending.

## Preserved submissions

| Attempt | Skill version | Commit | Immutable reference | GitHub status in the official notice |
|---|---|---|---|---|
| 184141 | v3.0.0 | `14d684d933dec40775d54e4c5e92b540856150c1` | [`submission-184141`](https://github.com/yky1427789279-glitch/weekly-skill-paper-to-deck/tree/submission-184141) | `work_match_needs_review` |
| 185151 | v3.3.1 | `20f02a7ea57e96fb1f671a8082211312dd28ae3d` | [`submission-185151`](https://github.com/yky1427789279-glitch/weekly-skill-paper-to-deck/tree/submission-185151) | Base total 74.00; scorecard has no separate GitHub-points field |

The commit and its complete `weekly-skill/` tree remain reachable even though later commits have advanced `main`.

## Release procedure

1. Run the package checks and end-to-end regressions.
2. Verify byte-for-byte equality between the submission package and `weekly-skill/` in this repository.
3. Create a new commit whose parent is the current remote head. Never force-push or rewrite history.
4. Create a version tag and, once the platform returns an Attempt ID, a `submission-<attempt>` tag at the same commit.
5. Keep `main` at that commit until the base score and GitHub check are resolved. Continue any new work on a separate branch.
6. Verify anonymously that the tagged `weekly-skill/SKILL.md` is publicly accessible and that CI ran against the same commit.

`GITHUB_URL.txt` points directly to `main/weekly-skill`, with `SKILL.md` as the work file, so the link and the submitted package root have the same interpretation.
