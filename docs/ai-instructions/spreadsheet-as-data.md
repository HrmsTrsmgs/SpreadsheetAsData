# SpreadsheetAsData project instructions

## Purpose and public API

Build a C#/.NET library others can build, test, use and review. Favor concise client code, local changes, distinct responsibilities, clear dependencies, abstractions for low-level APIs, centralized business conversions, understandable and testable public APIs, automated behavior tests, and a README that explains purpose, use and limits.

Use `docs/design.md` for detailed design. Before changing a public API, check current callers, tests and samples. In v0 prefer a more usable API even if compatibility may change. Check any breaking change against published README and design commitments.

## Specifications, decisions and continuity

Use the parts of AWS AI-DLC that clarify requirements through necessary questions, leave key decisions to humans and preserve enough repository context to resume. Adapt depth to the task and keep the existing TDD and review process. Do not import every stage or store full chats or operation logs. [AWS overview](https://aws.amazon.com/blogs/devops/ai-driven-development-life-cycle/) · [Adaptive workflow](https://aws.amazon.com/blogs/devops/open-sourcing-adaptive-workflows-for-ai-driven-development-life-cycle-ai-dlc/)

Use common AGENTS for recording rules and the [project entry point](../../AGENTS.md#specifications-and-records) on starting and resuming.

| Material | Record |
| --- | --- |
| Confirmed specifications, limits and usage | Relevant tests, README, `docs/typed-reading.md`, `docs/public-release-scope.md` |
| Important decisions, reasons and rejected alternatives | Decision records in `docs/design.md` |
| Agreed requirements and planned work | SpreadsheetAsData items in GitHub Project #1. Record purpose and scope for future work. Add agreed behavior and completion criteria to the same Issue or draft as work approaches. |
| Tentative or future options | Corresponding `docs/roadmap.md` entry. Use Skip tests in the subject's test class for concrete deferred cases. |

Avoid duplicating Project plans in document checklists. Before removing an old record, verify its destination, content and status. Check published scope against release tags and exclude unpublished changes.

## C# and Ruby

Run Ruby tests when Ruby code or fixtures change or when porting a C# change to Ruby. A C#-only change requires no Ruby test run unless it affects Ruby. Check whether changes to shared fixtures are intended for both implementations. Preserve compatibility of shared data even when Ruby is outside the current work.

## Test data

Use minimal Excel files that reveal the tested behavior. Follow existing fixture organization and separate unrelated cases. Opening and saving in Excel can change only Open XML namespace declarations or attribute order. Verify whether values or specifications changed and commit such binary noise only for an explicit reason.

## README and release preparation

See [current release checks](../public-release-scope.md#公開版の確認条件) and [release operations](../release-operations.md). Order the README for first-time users, showing high-level operations before lower-level APIs. Keep the Visual Studio, CLI, NuGet and sample-data entry points. Verify actual video behavior on GitHub and label a download link as a download. Consider Release assets for frequently revised videos to limit Git history growth.

## API docs and Pages

Generate C# API docs from authoritative XML comments. Prefer a generator that can run locally. Generate locally and verify the result before publishing Pages. Document reproducible maintenance steps in the README.

## NuGet and Visual Studio

Keep README claims, package contents, local checks and release steps in the right order. For integration visible only after publishing to NuGet, distinguish the local checks possible before release and manual checks after release. For Visual Studio presentation changes, have the user confirm the display before publishing.

## Before committing

Normalize only the edited files using repository-relative paths, e.g. `./scripts/Normalize-ChangedTextFiles.ps1 -Path @('README.md', 'docs/ai-instructions/common.md')`. Add `-Check` for a read-only check. Validate `ruby/spec/work_book_Shift_JIS_spec.rb` as CP932 and preserve its bytes because its source encoding is part of the test. Review the diff after normalization. For excluded files such as binaries and videos check purpose and size before committing.
