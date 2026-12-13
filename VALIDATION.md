# Verification scope for 1.0.2

The grouping preparation checks exact membership and unique ownership, stable metadata, official Skill frontmatter, UI invocation fields, Python syntax, local Markdown links, selected private-path/credential patterns and retained licenses. Maintainer checks bind each independently copied candidate, its SHA256SUMS and ZIP member bytes to the reviewed source inventory. Historical candidate files remain unchanged; derived selection indexes can point to the new candidate.

Available synthetic regressions are run against both source and an independent candidate copy. Environment-dependent skips are reported separately. The exact run counts and artifact identities are maintained with this release preparation; no historical total is presented as the count for this reorganized group.

Native Office acceptance, all-page visual review of real user files, real Excel connections and external calculation engines were not newly exercised. Tests use synthetic packages; portable structure checks do not prove layout or native rendering. The document-delivery scope was generalized without changing its executable schema or gate mechanics.

Version 1.0.0 identifies the chosen first stable public contract. It does not turn a structural pass or a limited synthetic check into universal behavioral, scientific, visual, legal or security proof. GitHub creation, push, tag and Release are separate from local candidate preparation. No plugin marketplace or other distribution platform was submitted during this grouping work.

## Historical verification context

The following pre-stable record, where present, describes its own dated artifacts and environment. It is provenance and limitation context rather than proof of this stable candidate's identity.

# Validation scope

Receiver checks: 2026-10-15, Windows, Python 3.13.14, with the pinned dependency versions in `office-authoring-kit/requirements.txt` installed in an isolated environment.

| Check | Result |
| --- | --- |
| Official Skill quick validation | All three entrypoints pass; UTF-8 mode is required by this receiver's validator |
| Office regression suite | 36 discovered: 34 pass, 2 capability skips |
| Excel regression suite | 15 pass |
| Local links, UTF-8, JSON/YAML, Python syntax and finite private-path/credential patterns | Checked on the assembled standalone source and candidate trees |

The Office skips are the Poppler-dependent PDF completeness test (`pdfinfo` unavailable) and directory-symlink installation/idempotence (Windows symlink privilege unavailable). Deployment dry-run and conflict protection still run. Portable content, package, image, chart, geometry and preservation regressions run against synthetic inputs.

Receiver corrections make five test fixture reads explicitly UTF-8 and separate symlink idempotence from portable dry-run/conflict assertions. No authoring implementation was changed. Metadata, relative links, licensing and distribution documentation were prepared separately from the frozen transfer snapshot.

No receiver Microsoft Office native automation, complete rendered-document visual acceptance, real Excel connected session, or fresh-client automatic activation was performed. Manual copying into an isolated discovery tree and path/content checks establish packaging only. Each actual document needs its own final-state checks. The earlier source-side native results are historical evidence and are not reported as fresh receiver acceptance.

## Current source regression result

The stable group source runs 76 synthetic regression tests: 74 passed, 2 environment-dependent skips, no failures. Official Skill quick validation passes for every member. Candidate copies are independently checked and exercised before release preparation is closed; these counts do not represent independent model behavior.

## Documentation patch 1.0.1

Version 1.0.1 changes the README, installation guide, release notes, changelog, stability note and version metadata so that installation and invocation are described for Claude Code as well as Codex. It also fixes `complete_pdf` in `word-authoring/scripts/powerpoint_macos.py`: running the kit tests with Poppler installed on a Chinese-locale Windows machine showed that `pdfinfo` metadata in the system code page made the strict text decode fail, so the page-count check crashed. The helper now decodes bytes leniently, and a new test feeds it non-UTF-8 metadata. Other member instructions, scripts, templates and schemas are byte-identical to v1.0.0. The native PowerPoint export itself (macOS only) was not exercised. The group's regressions and official Skill validation were re-run on the source and on an independent candidate copy for this patch. On the maintainer's Windows machine, Claude Code listed these members from its user-level skills directory; that shows discovery, not that every member's workflow was exercised under Claude Code.

## Patch 1.0.2

Version 1.0.2 adds one sentence to each member's delivery instructions so that final reports open with unresolved gaps, and adds the reporting rule to the installation guide. Scripts, tests, templates and schemas are byte-identical to v1.0.1. The group's regressions and official Skill validation were re-run on the source and on an independent candidate copy. No model-behavior evaluation was run for this instruction change.
