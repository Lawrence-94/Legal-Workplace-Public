# Legal Workplace — public demonstration

This public release demonstrates a legal document-processing toolkit with fictional examples only. It is not a copy of the production legal workspace and is not legal advice.

## Setup & use
- Install Node.js and Git. Run `npm ci --prefix tools` (Windows PowerShell: `npm.cmd ci --prefix tools`).
- Run `node tools/legal.mjs --help`, `npm --prefix tools run check`, and `npm --prefix tools test`.
- See [company profile example](knowledge/company-profile.example.md), [distribution example](examples/distribution-review.example.md), [Word tooling](.agents/skills/docx-tools/SKILL.md), and [public master sample](templates/contracts/exampleco-master-distribution-agreement.md).

## Public/private separation
Use a separate, access-controlled local or private workspace for all real work: company data, approved commercial positions, legal master templates, redaction dictionaries, inputs, matter folders, registers, credential files, and generated outputs. Never copy those into this public checkout. This version's profile and legal playbooks are simplified fictional examples. The redaction dictionary is also a fictional .example.txt file. Run tests in a disposable clone: they regenerate synthetic tracked fixtures, which are not automatically approved for publication. They are intentionally not substitutes for approved internal forms.

## Release gate
The exact paths and SHA-256 hashes in `public-allowlist.json` define this reviewed snapshot. No directory globs. Every new or changed file requires separate review and a deliberate allowlist update. Before committing, stage only approved files and run `node tools/public-release-guard.mjs`. Enable tracked local hooks in this public-only checkout with `git config core.hooksPath .githooks`. Hooks are local and bypassable; they supplement rather than replace an independent release review.

The pre-push hook checks each commit being introduced to the remote, and blocks unknown/changed files, symlinks, submodules, and private paths. It does not remove already-published history. Do not push a private workspace, force-push, or auto-update the allowlist. If private material was published, restrict exposure and plan history remediation with the repository owner.

See [public release procedure](PUBLIC_RELEASE.md).
