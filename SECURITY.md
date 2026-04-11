# Security Policy

## Supported Version

The current main branch is the supported release line.

## Reporting A Vulnerability

Do not open a public GitHub issue for a security-sensitive report.

Instead:

1. Prepare a minimal description of the issue.
2. Include reproduction steps, affected version, and impact.
3. Share the report privately with the maintainer through a non-public channel.

## Data Handling Notes

- The add-in can send selected Word document content to the configured AI provider, either through OpenRouter or through a local OpenAI-compatible server.
- API keys are stored locally with DPAPI-backed protection.
- Logs avoid full document text by default.
- Debug previews are disabled by default. If enabled locally for troubleshooting, session logs may contain truncated document text, prompts, and AI responses.
- Public releases should never include local logs, secrets, or private sample files.
