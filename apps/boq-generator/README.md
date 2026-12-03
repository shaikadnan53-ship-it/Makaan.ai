# BOQ Generator

An independently buildable tool for preparing construction Bills of Quantities.

## Current source capabilities

The supplied Python tool generates an IS 1200-style BOQ workbook from a room schedule, with a dashboard, summary, BOQ items, editable rates and input assumptions. It also includes an optional floor-plan image extraction path that requires an Anthropic API key.

## Initial audit status

The original `BOQ_Generator_Tool.zip` archive has been located and reviewed. Python syntax compilation and a template-to-BOQ workbook smoke test passed. The generated workbook opened successfully and contained the expected seven sheets and four dashboard charts.

See [TEST-RESULTS.md](./TEST-RESULTS.md) for checks and limitations.

## Repository source import

The archive's original source files and Excel binaries have not yet been committed here. This folder currently contains documentation only; it is not yet a self-contained build.

## Engineering and release gates

- Import the audited source and input/output workbook files.
- Add automated tests for formulas, units, edge cases and invalid inputs.
- Independently validate quantities against reviewed manual BOQs.
- Replace indicative rates with verified local rates.
- Build and test the Windows executable on a Windows runner.
- Obtain qualified engineering review before relying on estimates for procurement or construction.

**Preliminary estimating tool only. Not a substitute for a reviewed BOQ or qualified engineer's approval.**
