# Security Policy

## Supported versions

Litchi is pre-1.0 and under active development. Security fixes are made on
the `main` branch and included in the next release; earlier releases are not
patched.

## Reporting a vulnerability

If you have found a potential security threat, vulnerability or exploit in
this project or one of its upstream dependencies, please do not open a pull
request, a public issue or a discussion about it.

Submit your report through GitHub's
[private vulnerability reporting](https://docs.github.com/en/code-security/security-advisories/guidance-on-reporting-and-writing-information-about-vulnerabilities/privately-reporting-a-security-vulnerability)
on this repository.

We will triage the report and keep you informed of progress. We may ask
questions or request help reproducing the issue in the advisory, and may ask
you to verify the fix in the private advisory branch. Please do not publish
the vulnerability before the coordinated disclosure; we aim to publish within
90 days of the report.

Depending on whether you accept credit, you will be publicly attributed in
the advisory and may be mentioned in announcements.

We do not currently offer bug bounties.

## Security model

What Litchi guarantees when it reads untrusted files is described in the
[security model](docs/guide/security.md).
