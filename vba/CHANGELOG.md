# Changelog

## vba-v1.1.0 — 2026-12-22

First public release of the standalone VBA port (based on shevchenko.js 4.0.3).

- Six public inflection wrappers, generic case function, and range/array support.
- Embedded original rules, correction dictionary and classifier coefficients.
- Native VBA deterministic automaton, no external runtime dependencies.
- Corrects the Base64 allocation precedence bug from V1.
- Adds bounds checking and diagnostics to the test runner.
- Preserves the indeclinable spelling of Пікассо.
- Makes ToNominative private, as it does not reverse-inflect names.
- Replaces two conversation-specific test examples with synthetic combinations.
- Includes source modules, test corpus, generation scripts and original MIT notice.

The V1.1 patch passed 8,626 checks in Excel 2024. The repackaged release was verified using the independent embedded-data interpreter; Excel validation of this exact packaging is pending.
