# Outlook Web Add-ins

## Project rules

- Preserve the independent newsletter-manager, unsubscribe-manager and paperless-ngx add-ins, their manifests, explicit permissions, UI and hosting contracts. Read the root and affected add-in README.
- Use synthetic messages, fake attachment metadata and mocked Office.js/Graph/EWS/Paperless transports. Never read or move real messages, create Exchange rules, send mail, unsubscribe, sideload, upload attachments, alter permissions or invoke authenticated services without separately approved scope.
- Do not change Pages, hosting, manifests, product scripts, credentials or deployments. The README documents automatic publishing from main; no push or release is implied by these instructions.


## Agentic development (additive, development tooling only)

Read [framework methodology](.github/copilot-instructions.md), the
[shared ADF skill](.agents/skills/adf/SKILL.md) and
[project guide](docs/AGENTIC-DEVELOPMENT.md) before implementation.
Use the pinned native runner when the existing session and approved gates
support it, otherwise record the missing native check. The framework is
optional and never grants permissions. Keep existing product and security
rules intact; no remote writes, publication or deployment without explicit
separate owner approval.
