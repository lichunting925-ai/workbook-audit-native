# Code signing policy

Status: prospective SignPath Foundation applicant. No free-signing sponsorship or certificate has been approved. The attribution required by SignPath will be added if accepted, without implying present support.

Only binaries built from this repository's reviewed source and build scripts are eligible for signing. CI artifacts must be traceable to the source commit and build run. Signing requires manual release approval by the repository owner. Public releases must identify the commit, version, test status and file hashes. Product/file metadata must match the project and release version.

Roles: [lichunting925-ai](https://github.com/lichunting925-ai) is the proposed maintainer/reviewer and signing approver; ownership will be confirmed by repository creation while signed into that account. All maintainers and approvers must use multi-factor authentication before applying. Signing credentials must be held by the provider and never committed to the repository.

No third-party binaries, private workbooks or arbitrary uploaded executables will be signed. Source and CI review must cover installation, removal and network behavior. See PRIVACY.md. Signed builds must still pass normal Excel loading and acceptance tests; a signature does not establish functional correctness or guarantee acceptance by every application-control policy.
