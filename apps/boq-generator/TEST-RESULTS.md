# BOQ Generator — Initial Audit

Audit date: 2026-12-03

## Source archive inspected

Original archive: `BOQ_Generator_Tool.zip`

Contents inspected:
- `boq_tool.py`
- `BOQ_input_template.xlsx`
- `Sample_BOQ_output.xlsx`
- `build_exe.bat`
- `.github/workflows/build-exe.yml`
- `README.md`

## Checks performed

| Check | Result |
|---|---|
| Python syntax compilation (`py_compile`) | PASS |
| Generate blank Excel input template | PASS |
| Generate BOQ from the supplied template | PASS |
| Output workbook opens with openpyxl | PASS |
| Expected output sheets present | PASS |
| Four dashboard charts present | PASS |
| Formula strings contain no `#REF!` | PASS |

Generated workbook smoke-test output contained 7 sheets and 4 charts. 306 formulas were found.

## Important limitations — not production approval

- These are software smoke tests, not an engineering validation of quantity take-off formulas.
- Default rates are placeholders and must be replaced with current local SOR/DSR or supplier quotations.
- Wall lengths, opening sizes, service points and several settings can be assumed or auto-estimated; verify against dimensioned drawings.
- RCC, foundations and other excluded scopes must be estimated separately.
- GST and tax treatment must be confirmed for the actual contract.
- Floor-plan image extraction requires a valid Anthropic API key and the returned dimensions must be checked by a human.
- A Windows executable has not yet been built or tested on Windows.

## Repository import status

The source archive was located in the user's ChatGPT Library and audited locally. The original source files and workbook binaries have **not yet been committed into this GitHub repository**. The current repository contains the product documentation and this audit record only.

## Next engineering gates

1. Import the original source and workbook files into this repository.
2. Add automated tests for representative room schedules, opening deductions, wall areas, flooring, plaster, waterproofing, rates, GST and edge cases.
3. Independently verify calculations against reviewed manual BOQs.
4. Build and test the Windows executable on a Windows runner.
5. Only then consider a customer-facing release.
