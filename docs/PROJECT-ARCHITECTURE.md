# Project Architecture

## Product boundary
Makaan.ai is one startup with two independently buildable applications:

1. **Makaan AI Platform** — customer-facing construction estimation and materials marketplace.
2. **BOQ Generator** — focused Bill of Quantities preparation tool.

## Suggested repository layout

```text
apps/
  makaan-platform/
  boq-generator/
packages/
  estimation-core/
docs/
```

## Architecture principles
- Each app owns its UI, runtime configuration, deployment and app-specific tests.
- Shared domain logic belongs in estimation-core only when requirements and formulas are stable.
- Keep supplier/rate data separate from engineering quantity formulas.
- Keep secrets out of Git; use environment variables and documented examples.
- Validate all user inputs and surface assumptions in generated estimates.

## Current state
This repository is documentation and scaffolding only. It is not yet a complete or deployable application.
