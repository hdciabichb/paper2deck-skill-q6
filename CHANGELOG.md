# Change log — version C P0 repair pass

This log records only work performed on the local working copy during this repair pass. It is not a claim about upstream author activity or platform scores.

## Repaired in review pass E (2026-12-10, after running a real two-column paper end to end)

Real input for this pass: a 27-page two-column *Advanced Science* article (123,577 extracted chars, 10 figures) plus a 16:9 and a 4:3 template carrying real masters, layouts, theme colours, a footer line and an `sldNum` placeholder. Findings below are reproducible from that run, not from a synthetic single-column sample.

- **Quote gate false-failed on every real paper (critical):** the gate compared quotes after whitespace normalisation only, so PDF soft hyphenation (`pre- dict`, `immunosenes- cence`, `F2 -Ast@NGs`) made 18 of 32 honest quotes fail as "fabricated" — on a real two-column paper the pre-build gate could never pass, and the cheapest way out for an agent is to mangle the quotes it puts in `result.json`. Matching is now four-level (strict → hyphen/space-insensitive → inline-citation-elided → ellipsis fragments) and the report records `match_modes`. Wording changes are still caught: `role for Tregs` vs `role of Tregs` fails (regression test).
- **`figure`/`table` layout silently overlapped content (critical):** with `layout: figure` plus `bullets`, the python-pptx path filled the body placeholder on top of the picture, and the stdlib path drew a 12.13in text box over it. Reproduced in both renderers. The plan gate now fails `layout_mismatch:figure_with_bullets`, and both builders defensively promote to a left/right split, logging `layout_promoted` / `layout_split`.
- **Table header was dark-on-dark:** the table style paints the header with the accent colour, then the builder forced `color=BODY` (#1A1A1A) on the header runs — unreadable in projection. Header cells now get an explicit accent fill with white bold text, body rows alternate light fills, cells are middle-anchored.
- **Sparse pages left >50% blank:** the budget could only shrink. Added `grow_to_fill` (18→20→22→24pt, capped) plus middle anchoring when the fill ratio is under 0.62, with `fill_ratio` / `vertical_anchor` recorded per slide in `layout_log.json`.
- **No page numbers on the template path:** page numbers were only drawn when the layout had no placeholders. Now a real `a:fld type="slidenum"` is written at the template's `sldNum` geometry (fallback bottom-right), skipping the title slide.
- **PowerPoint COM preview always failed with a relative `--outdir`:** `SaveAs` rejects relative paths and the error surfaced as a generic `com_error`, so the whole preview step reported `no_renderer` on a machine that had PowerPoint. `SaveAs` now uses an absolute path; verified `status=ok` with 14 PNGs.
- **Multi-panel figures were unreadable at half-column width:** added `figure.crop` (`[l,t,r,b]` fractions, written as `a:srcRect` in the stdlib path and `crop_*` in python-pptx) so a slide can show only the 1–3 panels it discusses, and the caption now hugs the image's real bottom edge instead of the figure box bottom.
- **`fit_audit` could not see overlap:** it checked fonts/colours/layout names and reported `pass` on a deck whose text sat on top of an image. Added a shared geometry check (picture-vs-text overlap, out-of-bounds, unreadable font sizes) to both `fit_audit.py` and `pptx_verify.py`; the defective deck now fails, the repaired one passes.
- **Stdlib builder bullets collided with their own glyph:** `buChar` was written without `marL`/`indent`, rendering `•500 ng` with no gap and no hanging indent. Both are now emitted.
- **No contract-compliant `result.json` assembly:** the agent had to hand-write a large JSON that must preserve every `output_contract` field. Added `assemble_result.py` (skeleton from the contract, values from the real reports, `status` derived from artefacts and gate verdicts, `skill_evidence.contract_missing` must be empty).
- **`gain_evidence` used a different matching rule than the gate,** so it reported a 0.719 quote-verifiable rate for quotes the gate had already accepted. Both now share `pptx_verify`'s matcher (measured 1.0 / 1.0 / 0 review items on the real run).
- **Missing figure was silently dropped (fixed in pass E follow-up):** the python-pptx builder guarded image insertion with `os.path.exists()` and, when a path was wrong, emitted a deck with the figure simply absent (detected only by the later, more expensive post-build check), while the stdlib builder crashed. Both engines now resolve `figure.path` as absolute → relative to the plan file's directory → relative to cwd via a shared `resolve_asset()`, and raise `FileNotFoundError` with the exact candidate paths when nothing exists. Regression test asserts both builders fail on a missing image.

- **Figure paths were cwd-dependent:** a plan carrying `q6run/work/extracted/...` built only when launched from one specific directory; from another cwd the python-pptx path silently skipped the image and the stdlib path raised `FileNotFoundError`. Shared `resolve_asset()` now prefers the plan file's directory, and both builders fail loudly on a missing image with the candidate paths listed. See the 24th regression test.

## Regression tests added in review pass E

- Hyphenated PDF text no longer fails an honest quote, and the match is reported as `hyphen_insensitive`.
- A wording change (`for`→`of`) still fails the quote gate.
- Elided inline citations and `…`-joined fragments pass; an invented number still fails.
- `figure` layout with bullets is a plan-gate fail.
- Geometry check flags text-over-picture as a failure.
- Stdlib bullets carry `marL`/`indent`; table header carries a white-on-fill contrast pair.
- Sparse pages grow (≤24pt), dense pages do not.
- `assemble_result.py` preserves every contract field including an unknown vendor field and reports no missing keys.

## Repaired in review pass D (2026-12-10, after end-to-end simulation)

- **Figure/table/equation citation gate added:** `pptx_verify.py` now checks that every figure/table/equation number cited in the deck (`figure_ref` or explicit "Figure N / Table N / 图 N / 表 N" text) actually appears in the paper, blocking nonexistent references and shifted figure numbers (`figure_table_gate`). Wired into both pre-build and post-build gates and `result.json`.
- **Template layout matching de-ambiguated:** title slides no longer fall onto "Title and Content" merely because the name contains "title". `probe_template.py`, `pptx_build.py` and `pptx_minimal.py` now match exact name → name-prefix → substring and drop the ambiguous bare "title"/"标题" keys. Verified with the default 4:3 template: title→"Title Slide", bullets→"Title and Content", two-col→"Two Content".
- **Layout budget dead code fixed:** `layout_budget.measure_lines` had an unconditional early `return 0` (indentation error), which made the font ladder and title-overflow detection no-ops; long titles collided with subtitles and dense bullets never shrank. The function now returns the estimated line count; `budget_slide`/`budget_title` shrink fonts or report `trim` as documented. Title slides are budgeted at their real render size (title_size + 8pt).
- **Placeholder geometry preserved on non-16:9 templates (python-pptx):** the post-build geometry scaler rewrote explicit overrides onto placeholders, collapsing inherited ext/off values (observed zero-height title/body boxes and overlapping text with a 4:3 template). The scaler now skips placeholders; only builder-authored textboxes/pictures are scaled.
- **Double bullet glyphs removed:** filling a real body placeholder no longer prepends a manual "• " on top of the layout's own bullet character; the textbox fallback path keeps its own "• " so standalone decks still show bullets.
- **Page-number textboxes no longer misreported as body text:** the python-pptx standalone builder names its footer "pageno" and `fit_audit.collect` skips footer shapes, matching the raw-XML audit path.
- **Page-count gate added:** `pptx_verify.py PLAN --max-slides N` blocks builds that exceed a case-stipulated page limit and records `page_count_gate`.
- **Encrypted PDF detection:** the `pdftotext` fallback now surfaces its stderr and `extract_pdf.py` classifies password/encrypted failures as `encrypted_or_password_protected_pdf` instead of a generic no-extractor error.
- **Python-pptx mid-build failures fall back instead of crashing:** `pptx_build.py` now catches build exceptions and retries with the stdlib template-preserving builder, always writing `layout_log.json`.
- **Path guidance:** SKILL.md now states that `scripts/` lives next to `SKILL.md` (`/skills/weekly-skill/scripts`) so commands run correctly when the agent's working directory is `/app/work`.
- **SKILL.md exception table extended** with the rubric-listed cases: encrypted PDF, missing template fonts, insufficient placeholders, page-limit overflow, and image-form equations.

## Regression tests added in review pass D

- `measure_lines` returns >1 lines for long text (layout budget is alive).
- Overflowing body content shrinks font along the ladder and long titles reduce to 24pt.
- `--max-slides` exceeded returns `fail`; within limit passes.
- 4:3 template via python-pptx keeps placeholder geometry inheriting (no override xfrm) and rendered text boxes are non-zero height (test skipped when python-pptx is unavailable).
- `figure_table_gate` catches a deck citing "Figure 3" that the paper does not contain, and passes when the reference is corrected.
- `_pick_template_layout` maps title→"Title Slide", bullets→"Title and Content", two-col→"Two Content" without substring false positives.

## Repaired (pass C)

- **PDF extraction:** ensured successful PyMuPDF and `pdftotext` paths both write page-anchored `paper_text.txt`; outputs are cleaned before each run to prevent stale-file reuse; added optional whole-page PNG rendering for vector-only/scanned figure pages.
- **Evidence verifier:** a missing or unreadable paper/evidence input can no longer produce `summary.verdict=pass`; reports distinguish `pass`, `warn`, `fail`, and `incomplete`; the report is written before returning `0`, `1`, or `2`.
- **Slide geometry:** verifier now reads actual PPTX slide dimensions instead of assuming a 16:9 canvas; the Python-PPTX and OOXML builders scale generated geometry to the supplied template canvas, including 4:3 templates. The raw-XML verifier now reads shape bounds instead of treating an empty geometry list as an automatic pass.
- **Template probe:** added a standard-library OOXML path when `python-pptx` is unavailable; probe failures write an explicit failure report.
- **Template build fallback:** standard-library builder now transplants editable slides into the supplied template package, preserving the master, theme, layout parts, images, and notes master; it selects layouts by slide type and records fallback geometry honestly.
- **Python-PPTX template build:** existing sample slides are removed before new slides are added, while masters/layouts/theme remain, preventing unrelated template pages from appearing in the output.
- **Template audit:** added raw-XML auditing when `python-pptx` is unavailable; actual format mismatches count as failures; baseline comparison is optional and is not represented as a Skill-vs-Agent benchmark.
- **Preview renderer:** added a renderer fallback chain, stale-output cleanup, non-empty file checks, and explicit statuses for complete, PDF-only, and no-renderer outcomes.
- **Gain evidence:** removed the fixed `3 × slide_count` baseline assumption. Baseline comparison is emitted only when an actual baseline `result.json` is supplied; review-item counts are explicitly labeled proxies, not measured labor/time.
- **CLI self-check:** `pptx_minimal.py` without required arguments now returns exit code 2 rather than a misleading success code 0.
- **Documentation:** updated the execution protocol, status semantics, dependency fallbacks, and self-test commands to match actual script behavior.

## Regression tests executed

`python -m unittest discover -s tests -v`

- PDF text output and vector-page render: passed.
- Missing paper input returns `incomplete`, not `pass`: passed.
- Fabricated quote returns `fail`: passed.
- Standard-library template merge preserves master/theme/layout package and speaker notes: passed.
- Missing `pptx_minimal.py` arguments return non-zero: passed.

Additional smoke tests in the working environment:

- Standard-library template build + raw-XML fit audit: 2/2 pages matched, 1.0 fit-match rate.
- Python-PPTX template build: 2/2 pages matched after removing template sample slides.
- Figure/image embedding and notes: passed.
- LibreOffice PDF export and PNG preview: passed.
- `pdftotext` fallback: passed.

These are local synthetic regression tests, not the platform's three official cases and not a prediction of the final contest score.
