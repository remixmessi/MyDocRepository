# Contributing Guide

Thank you for your interest in MyDoc and for considering a contribution. This guide helps all contributors improve the project in a clear, reviewable, and verifiable way.


## Before You Start

- **Bug reports:** Search existing Issues before opening a new one. Include the run mode, operating system, project version, reproducible steps, expected behavior, and actual behavior. Remove personal information, access tokens, and other sensitive content from logs and screenshots.
- **Feature proposals:** For larger features, user-experience changes, or architectural work, we recommend opening an Issue first to discuss the use case, goals, and possible approaches. Small documentation fixes and clear bug fixes may go directly to a PR.
- **Security issues:** Do not post exploitable details of an unpatched vulnerability, credentials, or user data in a public Issue. Prefer a private contact channel with the maintainers. If you do not know how to reach them, ask to discuss it privately without including vulnerability details.

## Development Setup and Checks

The project uses Node.js 22 LTS, Corepack, and Yarn 4.9.2. After cloning the repository, install dependencies from the repository root:

```sh
corepack enable
corepack yarn install --immutable
```

Run checks appropriate to your changes, and report the commands you actually ran and their results in the PR:

```sh
corepack yarn typecheck
corepack yarn test
```

Depending on the affected area, also run the browser, cloud collaboration, or desktop end-to-end tests:

```sh
corepack yarn test:e2e
corepack yarn test:cloud
corepack yarn test:desktop
```

Desktop end-to-end tests require a desktop build first: run `corepack yarn desktop:build`, followed by `corepack yarn test:desktop`.

To run a specific Vitest test file:

```sh
corepack yarn vitest run tests/example.test.ts
```

If a check was not run or failed for an unrelated reason, state that clearly in the PR. Do not claim that an unrun check passed.

## Code and Commits

- Follow the surrounding code, callers, and tests before making changes. Keep each change focused; avoid unrelated refactors or formatting.
- Add or update tests for behavior changes and bug fixes. Update relevant user documentation when behavior changes.
- For changes to database schemas, storage, or backup formats, describe compatibility and upgrade impact, and consult the [database migration guide](数据库迁移.md) when validating affected scenarios.
- When adding dependencies or third-party assets, explain their purpose and origin, and verify that their licenses permit use and distribution in this project.

### Branch and Pull Request Workflow

1. External contributors must fork the project on the platform where they plan to open the PR, then clone their fork.
2. Add the project repository as the `upstream` remote, sync its default branch, and create a short-lived branch from it. Use a name that describes the change, such as `fix/session-cookie`, `feat/import-preview`, or `docs/contributing`.
3. Push your changes to your fork and open a PR from that branch to the upstream repository’s default branch.

Maintainers with upstream write access may push short-lived branches directly to the upstream repository and merge them after PR review. All changes to the default branch go through a PR.

Keep commit messages concise and descriptive, following the conventions already used in the repository. For example:

```text
fix(auth): prevent session renewal race
feat(editor): add import preview
docs: clarify setup steps
```

Each PR should focus on one issue or a set of closely related improvements. Keep commits easy to understand and review. There is no fixed commit-count limit, but unrelated work should be submitted separately.

## Pull Request Checklist

When opening a PR, include:

1. **Problem and goal:** Describe the problem being solved and link a related Issue, if one exists.
2. **Implementation:** Summarize the main changes and any important design decisions.
3. **Verification:** List the tests and checks actually run, their results, and anything that remains unverified.
4. **User-facing changes:** Include screenshots or a short recording for UI or interaction changes, and explain the user impact of behavior changes.
5. **Compatibility and risks:** Describe upgrade or data-compatibility considerations and known limitations, where applicable.

Before submitting, make sure that:

- The scope is clear and contains no unrelated files or machine-generated local data.
- New or changed behavior has been appropriately checked, and the PR accurately reports the results.
- Documentation, screenshots, and examples contain no secrets, access tokens, personal information, or real user data.

Maintainers may request additional tests, a narrower scope, or design clarification. Keep discussions respectful and focused. Before merging, address outstanding review feedback and ensure required automated checks pass.

## Open-Source License and AI Tools

This project is licensed under the [MIT License](../LICENSE). Contributions must comply with that license. Preserve applicable copyright and license notices for third-party code and assets. Do not submit credentials, secrets, personal configuration, runtime databases, real user data, sensitive logs, or unauthorized materials.

AI tools may assist with contributions, but authors remain responsible for reviewing and understanding submitted work and ensuring its correctness and license compliance. Report test, build, and review results accurately.

Thank you for contributing!
