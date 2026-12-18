# SpreadsheetAsData contributor instructions

Use the installed common instructions 2026-12-19.4 and TDD 2026-12-19.2 (codex-workflows b0b230f98b56f206126951a94d7c29e0eded407c) by component when available. Preserve project-specific rules and wait settings. For Codex, use Luna medium for routine general work and Terra medium for diagnosis and document/settings changes, subject to role-specific overrides. Specify the model and reasoning effort explicitly when launching or replacing a worker and verify the actual settings. Stop affected reuse or subsequent work on mismatch, preserve pending changes and approvals, and hand off at the correct settings. The TDD coordinator assigns phase workers using the applicable profile. The conversation owner keeps dialogue, decisions and approvals.


For common guidance and tdd-workflow, prefer the respective installed versions 2026-12-19.4 and 2026-12-19.2 (codex-workflows b0b230f98b56f206126951a94d7c29e0eded407c) over older versions below. Preserve project constraints, stage boundaries and existing fallbacks.

For issue origins and searches including unclassified issues, apply the relevant rules from common guidance `2026-12-16.1` (`codex-workflows` commit `c0468083fb1aa416a41f91fe6d98e0233b987372`). If absent from the installed guidance, see [the bundled rules](docs/ai-instructions/common.md).

## Active common guidance

Use the [shared version selection](#select-the-shared-version) below.

## Which instructions to use

- Start with the [version selection](#active-common-guidance) and the [project rules](docs/ai-instructions/spreadsheet-as-data.md). Workers read only the sections needed for their assignments.
- Use the [TDD entry point](docs/ai-instructions/tdd.md) for new or changed behavior, bug fixes and behavior-preserving refactors. Operational documentation and measurement-only tasks do not start product TDD. Use the [model policy](docs/ai-instructions/tdd/models.md) for delegation, coordinator fallback, RGR model and effort. It supersedes older installed assignments or prohibitions on fallback.
- For C#/.NET use `csharp-conventions` and the [project supplement](docs/ai-instructions/csharp.md#project-supplement). Read the bundled C# fallback only when needed.
- For TypeScript/React development, use `typescript-react-conventions`. If it is not installed, use the [bundled skill](docs/ai-instructions/typescript-react-conventions/SKILL.md).
- The lead follows [Project tracking](docs/ai-instructions/common.md#github-projects) for registration, progress, completion and PR links. Use [public contract design](docs/ai-instructions/common.md#design-and-dependencies), the [Green reuse check](docs/ai-instructions/tdd/green.md#reusing-code) and the [pre-completion Refactor rules](docs/ai-instructions/tdd/refactor.md#before-completing-refactor) for their respective decisions.
- For a new worktree-bound Codex chat follow [the common worktree procedure](docs/ai-instructions/common.md#git-and-worktrees).

## Select the shared version

Check the installed personal AGENTS (`2026-12-04.4`) and `tdd-workflow` (`2026-12-16.3`) separately. Use each installed source when its declared version matches. For an absent, unknown or different version, complete that responsibility using the [bundled common rules](docs/ai-instructions/common.md) or [bundled TDD workflow](docs/ai-instructions/tdd/run.md). Public contributors need no access to the private upstream repository. TDD source: `codex-workflows` commit `5888d239df2b9ceaf36bd1bc8a2906e116f4baca`.

The previous published baseline, common AGENTS `2026-12-04.3` and TDD `2026-12-04.1`, came from `codex-workflows` commit `fa5afdf059d2ac74f0d17b7295334ab9f32dd745`. This bilingual revision incorporates subsequent uncommitted upstream changes. The fixed-filename rule was synchronized from `2026-12-03.4` (`ebfa4f1ce4a90e863210f459b7fd599325672eb4`), and test design/setup from `2026-12-03.3` (`43b33d6d32ef1a2f02487a0cbd8176b891809608`). Apply the bundled [fixed-filename rule](docs/ai-instructions/common.md#interpreting-requests) and [test design and setup](docs/ai-instructions/common.md#test-design-and-setup) even with installed common AGENTS.

The coordinator takes its workflow and model policy from the same source. Give a worker only that source's shared stage rules and its own phase guide. Do not rerun its entry point on resumption. Project requirements govern model selection, technology, product constraints, IDE and work tracking.

## TDD stopping point

Normally take one case through its intended Red failure and the same cycle's verified Green without an intervening review wait. Stop at Red when the user says `Redまで` or a specification decision is needed. Preserve post-Green human review and commit approval.

## Pull requests

Handle documentation-only changes, including AGENTS, on the existing `main` worktree by default, following the [common documentation rule](docs/ai-instructions/common.md#git-and-worktrees). For code, tests or build configuration, branch from synchronized `main` and integrate via PR to `main`, including related docs. Review the diff before the commit. The PR records integration without another review. Describe purpose, verification and reasons for any skipped checks. Follow user instructions for push and PR creation.

After creating an integration PR, attempt the merge immediately. Report conflicts or required checks that block it. Honor an explicit PR-only, review-wait or merge-hold request.

## Specifications and records

On start/resume the lead checks GitHub Project and the [record index](ai-notes/README.md) for applicable specifications and decisions and reconciles them with Git. Follow the [recording rules](docs/ai-instructions/common.md#decisions-and-handoffs) for progress, handoffs and organizing AI work files.

- Confirmed specifications and examples: feature docs and tests. For decisions, reasons and rejected alternatives use [design records](docs/design.md).
- For agreed requirements, plans and completion criteria use the corresponding GitHub Project #1 item and the existing Issue body where available.
- Keep tentative specifications in the [roadmap](docs/roadmap.md) and concrete deferrals as Skip tests. Track progress, verification, review waits and next actions in the Project item. See also the [project-specific records guidance](docs/ai-instructions/spreadsheet-as-data.md#specifications-decisions-and-continuity).

## Publishing the library and adopting a release

- Version product-specific guides and skills in this repository. Track library changes and releases here. Link published user guides and skills from the matching product revision. Follow the [release procedure](docs/release-operations.md) and check the published version against its [documented scope](docs/public-release-scope.md).
- Consumers record the adopted version in their dependency configuration and use any usage guides or skills published for that release. Each consumer owns its settings, local instructions and adoption or upgrade work. When vendoring guidance, record the upstream release, preserve local changes on update and verify a representative use case.
- When adoption needs a library change, link the library Issue or Project item to the consumer item. Use only public references in public items. Verify release and adoption against their respective completion criteria before closing each item.

## Maintaining instructions

Keep policy in the corresponding `*.ja.md` source and check matching English instructions and links when it changes. Translation-only fixes may update English while preserving the Japanese policy. Use only the English set during ordinary tasks.

Keep cross-project policies in the common AGENTS, technology skills and TDD guides in `codex-workflows`. Synchronize the public fallbacks. Keep product specifications, adopted packages, verification targets and record locations here. Do not promote temporary logs or unagreed proposals, or copy another project’s data, release procedure or implementation indiscriminately.
