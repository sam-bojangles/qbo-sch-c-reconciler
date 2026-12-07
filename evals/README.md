# QBO to Schedule C Reconciler — Regression Eval Suite

Deterministic 23-case regression suite. Uses **Hamilton mock personas only** (zero live client PII).

## Run Command

```powershell
python "evals\eval_qbo_sch_c.py"
```

## Coverage (23 Cases)
- **E01–E04 (Rounding & Parsing):** Whole-dollar HALF_UP rounding, `.xlsx` fixture parsing, missing-sheet error guard, suspicious unmapped P&L detection.
- **E05–E08 (Classification):** Strict numeric prefix mapping, text fallback mapping, unrecognized-expense fallback to Line 27a, rebates/cash-back preserved on Line 6.
- **E09–E14 (Core Tax Reconciliations):** 50% meals disallowance, negative returns & Part III COGS, contractor & Schedule B interest reclasses, book vs. tax depreciation (both directions), synthetic Form 4562 / mileage / Line 30 home office lines.
- **E15–E17 (Boundary & Stress):** Odd-dollar meals rounding within `$1.00` tolerance, zero-dollar meals, full-stack combined stress test.
- **E18–E20 (Workbook & Stability):** 3-tab Excel output with live formulas + balanced green banner, out-of-balance red alert banner, 5x repeated-run determinism gate.
- **E21–E23 (Hardening Regressions):** Word-boundary `\bmeals?\b` guard against `"Oatmeal"`/`"Cornmeal"`, omitted `--depr` preserves book depreciation, explicit `--depr 0` adds back 100% of book depreciation.

## Release Gate
- `critical_cases_pass_rate = 100%`
- `overall_pass_rate >= 95%`
- `tie_out_variance <= $1.00` (exact `$0` on balanced fixtures)
