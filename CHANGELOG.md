# Changelog

## Unreleased

- **Hand edits: one override per slide.** `scripts/harvest_edits.py` keeps people's edits in `hand-edits/` beside the
  deck - `last-build.json`, `hand-edits.json` (edit / add / delete / move, each can be enabled, disabled or dropped)
  and frozen `store-*.pptx`. New commands `record` / `harvest` / `apply` / `list` / `enable` / `disable` / `drop` /
  `adopt`; moved slides are kept; CONFLICT (the spec changed a hand-edited slide) is reported, ORPHAN stops `apply`
  (`--allow-orphans`). `manifest` / `restore` remain as aliases; decks recorded with the old `edits/` files: `adopt`
  once. New classes `kHandEditStore`, `kHandEditHarvest`, `kHandEditApply`.
- **Structure check** (`scripts/structure_check.py`, optional): runs a package validator configured in
  `PPTX_VALIDATOR` (parts, content types, relationships, ids, schema child order); `build_deck.py --check` adds its
  findings as `structure` errors when one is configured, and skips it otherwise.
- **reference/ANIMATION.md**: an effect table with presetID / subtype and which recipes were played back in PowerPoint.
- **reference/COM.md**: "Measured COM behaviour" - 14 rules from a COM probe (placeholder type 7, no `fontScale` on a
  windowless save, flip before rotate, `SaveCopyAs` format 11 writes a ZIP named `.pdf`, ...).

- **HyperFrames clips in decks** (owner request 2026-10-26). New section *HyperFrames Integration* in
  `reference/MEDIA.md`: catalog block, brand kit (`brand.css` with `--brand-*` variables), data, type floor, render,
  then embed with a poster frame. It also covers transparent WebM/MOV overlays over native slide content (alpha
  checked in the files; playback in PowerPoint not yet checked) and the worker pitfalls (ffprobe, render cancelled
  when the shell exits).

- **Native animation from the spec, and an onion sheet to check it** (owner request 2026-10-26, techniques taken
  as ideas from StykAnimate - GPL-3.0, so no code). Any slide takes `animate`: steps with `target` (shape names,
  `*` patterns), `effect` (`appear`, `fade`, `float_up`, `wipe`, `zoom`, `path`), `at`, `dur`, `stagger` (groups by
  the first number in a shape's name), `ease` (`linear`/`in`/`out`/`in_out` -> accel/decel) and, for `path`, points
  in pt with an optional smooth `curve`. Written as one automatic `<p:timing>` sequence with absolute delays; an
  unmatched target or a build over 5 s is a `fit:` error. New `scripts/_animate.py` (`kAnimSchema`, `kMotionPath`,
  `kTimingXml`, `kSlideAnimation`, `kTimingReader`) and `scripts/onion_sheet.py` (frames per beat, ghost of the
  start, arrival numbers, motion paths). Self-test: `scripts/selftest_animate.py` (12 checks); schema regenerated.

- **Several decks in one call** (benchmark round 10: 22-23 tool calls for five decks against ~11 for plain Claude,
  one `--plan`, one `--check` and one image read per deck). `build_deck.py a.json b.json --check --apply` runs every
  spec (three at a time), prints one `batch summary`, one `contact-all.png` with a row per deck and a `BATCH-JSON`
  line; exit = worst deck. `--check` now prints a `slides:` table (pattern, title, findings or `ok`) and needs no
  `--out` (deck beside the spec). SKILL.md opens with a *Fast path* that front-loads the patterns and slide fields,
  so a clean brief needs no reference file. New `scripts/_batch.py`, `scripts/selftest_batch.py`.

- **A dark direction's cover and dividers stay dark** (benchmark round 10: a post-mortem on `night-terminal` /
  `blueprint` opened on a light slide before dark body slides - "a clash"). The cause: covers and section slides
  were always full panels in the *text* colour, which is light on a dark direction. New `kCoverTone` in
  `build_deck.py`: on a dark direction (background darker than mid-grey) covers and dividers keep the deck's
  background with the accent rule and band; light directions keep their deliberate dark panels. Deck-level
  `"cover": "auto" | "panel" | "plain"` overrides; `panel` on a dark direction is a spec warning, an unknown value a
  spec error.
- **Plan vs actual on a `timeline`** (round 10: the post-mortem's plan-vs-actual slide was a two-bar chart or a
  rail with "M6 (plan)" and "M9 (actual)" as events). `plan` and `actual` on every event (`[start, end]` in units
  from the project start, or `[at]` for a milestone date) and an optional `unit` (`month` default, `week`, `day`,
  `quarter`) draw one row per milestone: planned bar above actual bar, the overrun past the planned end in the
  accent, the slip labelled in units at the row's end, an `M1..Mn` axis, the largest slip's label bold, and a
  `PLAN VS ACTUAL:` line per milestone in the notes. New `kPlanActual`; spec errors for a missing field, an end
  before its start, a bar against a milestone and an axis over 104 units. Self-test: `scripts/selftest_timeline.py`
  (10 checks); schema regenerated.

- **Implausible invented goals and terse objection answers are spec warnings** (benchmark round 10: a launch deck's
  "3 deals each by 31 March" for 25 sellers meant ~75 deals in a month against 120 a year; both runs' objection
  answers were fragments). New `scripts/_plausibility.py`, called from `kSpecCheck.Warnings` (so `--plan`,
  `--check` and plain builds): `kTargetCheck` finds per-person goals ("N deals each", "per salesperson"), the
  headcount (a `facts` entry such as `sales_team`, or "25 sellers" in any text), the period ("by 31 March" from the
  cover/footer month, per week/month/quarter, "first 30 days") and the deck's total target, and warns when goal x
  people is over half the target in one month or the implied year over twice it; asks for the headcount when a goal
  sits beside a total without one; and warns when the goal's number is neither a fact nor named in the slide's
  notes `assumptions`. `kObjectionCheck` warns on an objection / FAQ slide (`compare` or `table`) with an answer
  under six words. On the round 9/10 thisskill specs and the example deck it fires only on the two slides the
  judges marked down (run 2 launch s8 goal; both launch s7 objection slides). New CONTENT.md sections
  [goals](reference/CONTENT.md#invented-goals-must-add-up-to-the-stated-target) and
  [objections](reference/CONTENT.md#objection-answers-claim-proof-action), SKILL.md rule 9; selftest checks in
  `scripts/selftest_plausibility.py`.
- **Fewer build loops: ready edits, `--apply`, a dry build in `--plan`** (benchmark rounds 8-9: this skill's maker
  used 16-21 tool calls against 7-12, mostly re-fixing text-length findings by hand):
  - *Ready edits* (new `scripts/_suggest.py`: `kShorten`, `kSuggest`, `kSpecPatcher`; context injected by
    `build_deck.kSuggestContext`): every finding that needs no new facts gets a measured replacement, printed as
    `suggest: slide N (id) field: 'old' -> 'new' (how)` - over-limit texts, titles past two lines (measured in the
    deck's heading font), bullets over 80 / compare points over 60 characters, a quiz answer slide's default title
    (from the slide's own `explain`), a kpi trend that repeats another slide's chart, slides well over their word
    budget (secondary detail only). Shortening only removes or abbreviates words; removed text goes to the notes.
    A cut that would land mid-phrase is only a `proposal`; content (a cost, a target number, points) stays a
    `question: ... needs ...` line.
  - *`--apply`* (with `--plan` or `--check`, `kSuggestFlow`): writes the edits and the builder's auto-fixes into the
    spec (`<spec>.before-apply.json` keeps the previous file; figure tokens kept - such a field is `skipped:`),
    then plans or builds the patched spec in the same call. New notes field `moved` (`MOVED FROM SLIDE:`);
    `spec.schema.json` regenerated.
  - *`--plan` dry build* (`kBuildDeckApp.PlanDry`): builds the spec-with-edits into a temporary file beside the
    spec (deleted after), so unfit text and layout lint show as `plan: fit` / `plan: lint` before the first build.
    The summary line counts ready edits and questions. `--check`'s `CHECK-JSON` gains `suggestions`.
  - *One line per finding* (`kCheckReport.Distinct`): the same fit message from two passes, and a lint finding its
    spec warning already states (`ask_without_cost`, `target_not_measurable`, the answer slide's `title_is_label`),
    are listed once.
  - *Word counts*: a quiz's `explain` and `answer_title` (answer slide or notes) and auto-moved text no longer count
    toward the quiz slide's budget - adding an `answer_title` used to push the quiz over its budget.
  - Replay (`_scratch/loops`: the three bench9 specs with typical first-draft flaws - long titles, over-limit
    points, long bullets, no answer title, an ask without cost, an unmeasurable target): hand-edited fields 15 -> 5
    (the five are the questions only the author can answer); build calls 2 / 2 / 2 with the new flow
    (`--plan --apply`, answers, one clean `--check --apply`), against 2-3+ for an agent fixing what the old output
    listed by cutting to the stated limit (the QBR deck still had unfit text after its first `--check`).
  - `SKILL.md` checklist is now spec -> `--plan --apply` -> answer -> `--check --apply` -> done; `BUILDER.md`
    *Ready edits and --apply*, `WORKFLOW.md`. Self-test `selftest_suggest.py` (9 checks).

- **Improving a deck someone already has** - two scripted routes, chosen in the new `SKILL.md` section
  *Existing deck: restyle or keep the look*:
  - *Restyle* (`scripts/extract_spec.py`, `kSpecMapper` / `kExtractSpec`): reads an existing .pptx - plain text
    boxes as well as placeholders - into a best-effort `build_deck.py` spec: chart / kpi_chart (chart data, a
    one-category chart turned), table, image (pictures saved to `<spec>-media/`), cover, big_number / kpi (large
    figures with the label under each), statement with the ask, timeline (date columns), compare / process
    (heading + detail), bullets. Slide numbers, footers and number badges are dropped; text over a field limit
    is cut at a break and the full text goes to the notes as `MOVED FROM SLIDE:`, each gap a `flag:` line.
    `--compare REBUILT` (`kTextCompare`) checks every word and figure of the source (text, tables, chart labels
    and values, notes) is in the rebuilt deck; exit 1 names what is missing.
  - *Keep the look* (`scripts/improve_deck.py`, `kNotesRepair`): `fix_deck.py`'s safe fixes, then a spoken-script
    DRAFT on slides whose notes are missing or have no script, written only from the slide's own title, lines,
    figure labels and chart/table data (`scripts/_deck_content.py`, `kSlideContent` / `kNotesDraft`, shared with
    extract_spec), marked for review, the original notes kept below the divider; then the lint report.
  - Verified on the six bench9 decks (`_scratch/bench9/plain`, `pptxskill`): extract -> build lints 0 errors on
    all six and `--compare` reports every word and figure kept; PowerPoint renders before / restyled / improved
    in `_scratch/edit-demo` (`*-sheet.png`). `reference/AUDIT.md` and `scripts/README.md` updated; self-test
    module `scripts/selftest_edit.py` (12 checks, run by `selftest.py`).

- **Icons and pictures** (`scripts/_icons.py`, `build_deck.py` `kSlideIcons` / `kImageText`):
  - *Bundled icon set*: 101 Lucide icons (ISC, unmodified SVGs from lucide-static 0.460.0) in `assets/icons/` with
    `LICENSE`; attribution in `NOTICE` and `README.md`. Names are the file names; aliases such as `money`,
    `warning`, `people`, `email`.
  - *Drawn as editable vector shapes*: each icon is one native shape with a custom geometry (SVG path, circle,
    rect, line, polyline and arc commands converted to DrawingML moveTo/lnTo/cubicBezTo), stroked in the theme
    accent with round caps - recolours with the theme, editable with Edit Points. Chosen over PNG (needs a
    rasteriser, blurs), SVG pictures (PowerPoint 2016+ only) and EMF (uneven in LibreOffice); all 101 verified
    in a LibreOffice render and the demo deck in a PowerPoint render (`_scratch/icons-demo`).
  - *Spec*: `"icon"` on `kpi` metrics, `compare` columns, `process` steps and undated `timeline` stages; `"icons"`
    (one per item) on `bullets` tiles; `"none"` per item. Without named icons they are chosen from the items'
    words when every item gets a distinct one; `"auto_icons": false` on a slide or the deck turns that off. An
    icon is drawn only where it fits, all of a set or none; named icons with no room are listed on stderr as
    `icon:`. Unknown icon names are spec errors.
  - *Accessibility*: an icon beside its text is marked decorative (PowerPoint's `adec:decorative` flag); one that
    replaces a step number gets alt text. `lint_deck.py` `IsDecorative` now reads the real PowerPoint flag (it
    looked only for an `a16:decorative` element PowerPoint does not write).
  - *New pattern `image_text`*: a cover-cropped picture on one half (`side` left/right), points as accent-edged
    cards on the other, optional caption; `alt` is required (spec error). An `image` slide without `alt` is now a
    spec warning. `spec.schema.json` regenerated; `reference/BUILDER.md` *Icons and pictures*; self-test
    `CheckIcons`.

- **Build into a company template** (`scripts/_template.py`, new: `kTemplateMap`; hooks in `build_deck.py`):
  - `--template brand.potx` (wins over the spec's `template`) and `--inspect brand.potx` (size, the five colours the
    builder paints with, fonts and whether installed, each layout's role, the mapping, master footer text, example
    slides to drop, warnings; builds nothing). A missing template is exit 2, no error report.
  - Layout per pattern: `title` -> the cover layout, `section` -> the divider, everything else -> *Title Only*;
    roles from layout names (renamed layouts like *Cover* / *Chapter Break* / *Headline Only* included) or, failing
    that, from the placeholders, with fallbacks. Before, every slide used *Title Only*.
  - The template's example slides are dropped together with the sections / custom shows that listed them (left
    behind, PowerPoint offers to repair the file). Masters, logos and the theme stay; the master's footer text
    becomes the deck `footer` when the spec has none.
  - Warnings (`spec warning: template ...`, in `--check` too): missing cover/divider layout, a slide size that is not
    16:9, theme colour pairs under WCAG (text/muted on background and card 4.5:1, accent 3:1, background on accent
    4.5:1), theme fonts not installed.
  - Fix: in template mode text boxes did not name a font, so headings set as values (a kpi's `41.2 M`) rendered in
    the body face while fit was measured in the heading face (lint `unwanted_wrap` on Georgia/Verdana). `Text` and
    `ShapeText` now always name the theme fonts (`+mj-lt` / `+mn-lt`).
  - `scripts/make_test_templates.py`: two fictional templates (16:9 `.potx` with renamed layouts, logo, footer and an
    example slide in a section; 4:3 `.pptx` with a failing accent and a missing heading font) in
    `examples/templates/`. Verified: `examples/spec/sample-deck.json` built into the `.potx` lints 0 errors / 0
    warnings and renders in PowerPoint (`_scratch/template-demo`). Self-test `CheckTemplates` (11 checks, one with
    `--com`). `reference/BUILDER.md` (*Building into a company template*), `SKILL.md`, `scripts/README.md` updated.

- **Visual check on the renders** (`scripts/visual_check.py`, new; PIL + numpy, no new dependency): looks at the
  slide images for what geometry lint cannot see - `empty_area` (an empty band across the content area, empty card
  interiors included: warn when ≥ 27 % of the slide height and running down to the footer, info otherwise; a big
  empty block beside the content: info), `unbalanced`, `crowded`, `list_like` (5+ aligned one-column rows) and
  `deck_outlier` (occupancy far from the deck median), each with a spec edit; text or `--json`, `--metrics` for
  tuning. `build_deck.py --check` runs it on its LibreOffice renders and lists the findings as `visual_*`
  (`kBuildDeckApp.Render`, two lines). Tuned on the round-9 PowerPoint renders against the judge: all 8 slides the
  judge called empty are flagged (6 warn, 2 info), 6 of 9 warnings are on judge-named slides (7 counting P
  phishing s3, named for small card text), the example deck gets 0 warnings (PowerPoint and LibreOffice renders).
  Selftest: four checks on synthetic renders and metrics. Documented in `reference/AUDIT.md` (step 5) and SKILL.md.
- **Near-bullet slides from benchmark round 9** (the judge named phishing s3 - five short `bullets` drawn as
  numbered bands - and four-day s3 - a `compare` with three short points a column drawn as bulleted text):
  - *Tiles for a short set* (`kSlidePatterns.BulletTiles`): three to five `bullets` items of ≤ 50 characters each
    (`TILE_ITEM_MAX`) become numbered tiles side by side - tint, accent top edge, a large accent number over the
    phrase. Two items, or any item of 51-80 characters, keep the numbered bands; six or seven the two-column grid.
  - *Point cards in compare* (`kSlidePatterns.CompareCards`): when every point is ≤ 60 characters
    (`COMPARE_CARD_MAX`) and a column has at most four, each point is its own card under the heading (background
    colour, accent marker - soft on the non-highlighted column), one height and one text size across columns. A
    longer point keeps the bulleted columns and gives a new spec warning (`kSpecCheck.Warnings`).
  - Verified in a PowerPoint render: before/after in `_scratch/r9fix` (`before/`, `*-render/s003.jpg`); the three
    bench9 decks and `examples/spec/sample-deck.json` lint 0 errors / 0 warnings. `reference/BUILDER.md` updated;
    self-test `CheckRound9` added and the round-7 band checks moved to tiles.
- **Chart findings from benchmark round 8** (`build_deck.py`):
  - *Every category label shows*: a kpi trend labelled only by its ends (`trend_labels: ["Q1", "Q4"]` over four
    values) drew blank Q2/Q3 bars; two labels that are one prefix plus a number counting up one per value
    (`Q1`..`Q4`, `2023`..`2026`, `Week 1`..`Week 6`) now fill in every label (`kSlidePatterns.SpanLabels`). Any
    other pair keeps the ends-only labelling. Every chart's category axis also gets `c:tickLblSkip val=1`
    (`EveryCategoryLabel`), so PowerPoint never drops alternate labels it judges too tight. Verified in a
    PowerPoint render of the QBR deck (slide 2 shows Q1-Q4).
  - *Repeated chart data is a spec warning* (`kSpecCheck.ChartedSeries`, `RepeatWarnings`, shown in a build,
    `--check` and `--plan`): two slides charting the same numbers (a chart series or a kpi / kpi_chart metric
    trend, two or more values) - typically a summary slide re-drawing the detail slides. `SKILL.md` and
    `reference/CONTENT.md` say a summary states its conclusions in words or KPI figures and the detail slides
    carry the charts. Self-test `CheckRound8` covers both.
- **Speaker notes are a spoken script first** (benchmark round 8 scored notes 6.0, down from 9.0: they read as
  `KEY FACT:` / `FACTS:` / `ASSUMPTIONS:` / `SOURCES:` forms, not words to say):
  - New notes field `say` (string or list): 2-5 sentences the presenter says, point first, figures with their
    source in-line. It is written first; then a divider, `--- For the presenter, not to be read out ---`, and a
    brief reference: `Assumed (confirm before presenting):`, `Pitfalls:`, `Sources:`, `Q&A:`, plus what the pattern
    and deck add (callouts, quiz answer, moved text, deck-level `Sources:`). One item stays on one line
    (`kSlideText.NotesScript`, `NotesReference`, `RefLine`; `NotesText` composes them).
  - Backward compatible: without `say`, `key_fact` and `facts` become the script's sentences (no labels); with
    `say`, `facts` go to the reference as `Figures:`. String notes are unchanged.
  - New lint info `notes_no_script` (fewer than 12 words of prose before the divider; `kRules.ScriptWords`,
    shared with the builder), with an `edit:` line in `--check`; `--plan` shows `SAYS: ...` or marks
    `(no spoken script yet: write notes.say)`. `spec.schema.json` regenerated.
  - `examples/spec/sample-deck.json` rewritten with `say` scripts; `CONTENT.md`, `BUILDER.md`, `AUDIT.md` and
    `SKILL.md` rule 9 describe the script-first shape. Self-test checks for the new shape, the lint code and `--plan`.
- **UTF-8 stderr** (`kShared.kRun.Main`): stderr is reconfigured to UTF-8 like stdout, so a spec warning quoting
  slide text with a no-break space no longer crashes a caller that reads the output as UTF-8.

- **LibreOffice found off PATH** (`render_lo.py`): `kLoRenderer.FindSoffice()` looks at `KPS_SOFFICE` (the exe or
  its folder), then PATH, then the usual install folders; `kLoRenderer.Available()` is what `build_deck.py --check`
  and the self-test now use, so an unpacked no-admin LibreOffice is no longer skipped.
- **Design criticisms from benchmark round 7** (`build_deck.py`):
  - *No bare bullet slides*: `bullets` with short items (≤ 80 characters) become numbered bands (up to five,
    `BulletRows`, now with a number badge each) or numbered cards in two columns (six or seven, new `BulletGrid`).
    A list with a longer item stays a list, now on an accent rule, and gets a spec warning to shorten the points.
  - *Level stage and timeline labels*: undated stages and dated timelines with up to five events put every label
    in a tinted card below the rail, one row, same top (`StagesInRow`, `TimelineInRow`, `LabelCards`); dates sit
    above the rail. Labels prefer two even lines at a smaller size over three (`RowLabels`, never below 32 pt, never
    a word wider than its column). Six or seven events, or labels too long, keep the alternating layout.
  - *Charts fill the slide*: a chart caption that fits two lines sits above the chart on an accent rule and the
    chart takes the full width (`ChartWithLead`); only a longer caption keeps the side column.
  - *Timeline window*: new optional `window` on `timeline` (`"Jan-Jun"`); a dated event outside it - or outside
    the one month range the slide's title or notes state - is a spec warning, unless its label says
    "after"/"before" (`kSpecCheck.WindowWarnings`, `MonthRanges`). `spec.schema.json` regenerated.
  - *Claim outranks its support*: a statement claim beside points is sized as `Title()` will draw it (at most 3
    lines only at display size), so the box, the support line and the vertical centring follow the real size; the
    support line is at most three quarters of the claim's size. `Title()` no longer lets the widow fix drop a
    three-line display claim below display size, where it would be shrunk to two lines.
  - Self-test: `CheckRound7` (numbered bands and grid, level stages and timeline, full-width chart, claim vs
    support, window and long-bullet warnings).

- `lint_deck.py` reports `a11y_missing_alt_text` on a table with no alt text (it already did on pictures and
  charts), and treats a default shape name as alt text ("Picture 3", "image1", "Chart 2") as missing, like a bare
  file name ("photo.jpg"). `fix_deck.py --only alt` writes table alt text from its header as before.

- A cost table's large total keeps a short unit on the same line ("410 k"); a lone "k" under the number read as a
  stray letter in PowerPoint (Windows test session).
- Benchmark round 7 on Windows (real-PowerPoint renders): this skill first, 8.22 vs 6.78 vs 6.45.
- `build_deck.py` with a spec path that does not exist exits 2 with "spec not found: <path>" instead of halting
  with an error report (found by the Windows test session, step 4).
- **PowerPoint Live: no Fix button for a picture's alt text.** `deck_lint` marks `a11y_missing_alt_text` fixable
  only on a chart or a table (`kLintBridge.IsFixable`); a picture offers only Ask Claude. Any change now re-lints,
  so a fixed alt text no longer stays listed from the cache.
- **PowerPoint Live: code that quits PowerPoint.** `powerpoint_run` with `app.Quit()` returns `deck_closed: true`
  (plus `app_quit: true`), drops every reference so PowerPoint exits, and the next call says "no deck is open"
  without starting PowerPoint again (`kPowerPointLive.IsRunning`, `Quitted`).
- **Rough edges from benchmark round 6:**
  - *Email callouts in reading order*: markers, explanation list and notes are numbered from, to, subject,
    attachment, then body lines top to bottom, whatever order the spec lists them in (`kSlidePatterns.ReadingOrder`).
  - *One word count*: `--plan` and lint count visible words the same way (`kRules.WordCount`: tokens with a letter
    or digit); `--check` counts a built slide's words from its spec, as `--plan` does.
  - *Measurable targets*: a time window alone ("<= last 6 months", "by Q3") is not a target; a number needs a unit,
    a comparator or a count ("4 of 4") and a named metric (`kRules.Measurable`, spec warning and
    `target_not_measurable`).
  - *The ask states its cost*: new lint `ask_without_cost` and a spec warning when a decision box nowhere says
    what it costs (money, time, FTE).
  - *Quiz answer slides*: a spec warning when `answer_title` is missing or only a letter ("Answer: B").
  - *`{change|abs}`*: the change without its sign, for text that already says the direction ("up {change|abs}").
  - *Titles in wide theme fonts*: the builder shrinks a title until it takes no more lines than lint accepts
    (3 for a display title, else 2) - Verdana on Windows made a statement title 4 lines.
  - *Windows: a closed stdout pipe* (`--plan | head`) raises EINVAL there, not BrokenPipeError; it is now a
    quiet normal end on Windows too.
  - Self-test: rule checks for the above (173 checks).

- **Speed round: fewer loops for an agent** (round 5: 205 s / 107k tokens / 26 tool calls for three decks, against
  plain Claude's 165 s / 77k / 10 - the scripts take seconds, the cost was one problem class per build loop):
  - *Automatic fixes* (`scripts/_autofix.py`, `kAutoFix`): when text does not fit, the builder changes the spec in
    memory and rebuilds (up to six rounds): drops filler words, writes units short (`41 percent` → `41 %`,
    `19.8 MUSD` → `19.8 M` with `(USD)` moved into the tile label when it has room), cuts the longest detail text
    of the unfit shape at a clause boundary and puts the whole original in the notes as `MOVED FROM SLIDE:`, and
    splits a `bullets` slide that says `"allow_split": true` (new spec field; also before the build when it has
    more than seven items). Every change prints as `auto: slide N (id) field: ...`; `--no-auto` switches it off.
    Exit 3 only when text still does not fit after the fixes.
  - *One-call check*: `build_deck.py spec.json --out deck.pptx --check` = build + lint (in process) +
    `render_lo --sheet` when LibreOffice is installed + one summary: every problem of every class (spec, fit,
    every lint finding) sorted by slide, with the shape and an `edit:` line naming the spec field, the contact
    sheet's path, and a `CHECK-JSON` line. Limit-only spec errors still build under `--check` so the rest is
    reported in the same pass (exit 2). The builder records problems structured (`kDeckBuilder.Report`, `Issues`,
    `LintItems`) instead of only as text.
  - *`--plan` pre-checks* (`kPlanCheck`): visible words against the pattern's budget (advice) and the title
    measured in the deck's heading font, as `plan:` lines, plus a one-line tally.
  - *Lean `SKILL.md`* (18,655 → about 7,700 bytes, 169 → 84 lines): the New-deck path is a six-step checklist;
    the long prose (new deck in detail, showcase-first, the iteration loop, the anti-patterns table) moved
    verbatim to the new `reference/WORKFLOW.md`; BUILDER.md gains *Automatic fixes and --check*.
  - Benchmark README: a *Speed* section (method and the measured time / tokens / tool calls) and a speed column in
    every round's table.
  - New self-test group `CheckAutoAndCheck` (11 checks); the three detection checks that expect exit 3 run with
    `--no-auto`. Schema regenerated (`allow_split`).

- **Rough edges from benchmark round 5** (thisskill9: each passed builder and lint and only the render showed it):
  - *A tile value wrapping onto its label* ('19.8 MUSD' on a kpi tile): `FitLine` measures a value in the theme
    font AND the face LibreOffice substitutes (`kDeckBuilder.LineWidth`) and reports `fit: … value does not fit on
    one line` (exit 3) when even the smallest size wraps; lint's `unwanted_wrap` measures the substitute too.
  - *A risk mitigation running past its card*: `Fit` measures every box with `kMeasure.LooseHeight` (the taller of
    the theme font and its substitute), and lint's `text_overflow` measures body text the same way.
  - *Content on the footer*: the footer band is reserved - a text box reaching into it is `fit:` (exit 3); a big
    number with points shrinks the number, then the points (to the floor) to end above it; a timeline's labels fit
    the room below the rail as well as above. The builder's layout check now reports every lint **error** of its
    own output (`shape_overlap` etc.), plus `unwanted_wrap` and `body_below_floor`, as unfit text: `--lint` printing
    errors with exit 0 cannot happen any more.
  - *`build_deck.py --plan | head` filed an error report*: a BrokenPipeError on a stdout whose reader has gone
    (`kS.OutputGone`) is the normal end of the output - the handler passes it on unreported, `kRun.Main` /
    `kRun.Finish` point stdout at devnull and exit quietly with the code so far (`kRun.QuietEnd`).
  - `grid_monotony` no longer fires on a built timeline or on a row where one box differs in fill, weight or size
    (the highlight).
  - A `statement` with `decision` takes `points`, as the docs promised: the ask, then the reasons as numbered cards
    in a row (`ReasonCards`).
  - Points, support lines and captions (under a big number, beside a statement, under a decision) never go below
    the 27 pt floor however short (`Fit(..., Floor=)`), and lint's `body_below_floor` checks these roles at any
    length and size.
  - New self-test check group `CheckRound5` (7 checks).

- **No title widow in the substitute face either**: `kDeckBuilder.BalancedWidth` now balances the theme font AND
  the face LibreOffice substitutes for it (`kMeasure.Substitute`, new helper `AnyWidow`), `Title` drops up to 8 pt
  when no width balances both, and lint's `title_widow` measures both faces (naming the substitute). The round-4
  statement claim no longer leaves 'fast' alone in DejaVu Sans; a new self-test check proves it under `--ci-fonts`.

- **Titles measured right under any font set** (the self-test passed locally but failed 6 checks on the CI runner,
  where fontconfig substitutes the wide DejaVu Sans for Aptos instead of Inter): a content title whose own font and
  LibreOffice's substitute wrap differently is no longer narrowed to two lines that overflow its box - every
  candidate size/width is measured against the title's height, and failing all, the title shrinks until the loose
  wrap fits. A widow is checked in the substitute too. A statement claim no longer shrinks below the display size
  while taking three lines. `PPTSKILL_FONT_DIRS` overrides the scanned font folders; `selftest.py --ci-fonts`
  reproduces the runner's fonts; the balanced-title check measures with the deck's theme font and its substitute.

- **Computed figures** (blind benchmark round 4 ranked the skill first, 8.50, but its QBR said 2026 revenue was
  "21.8 MUSD" - "sum of quarters" - for quarters of 4.1 + 4.6 + 5.2 + 5.9 = 19.8; nothing checked computed figures):
  - New `scripts/_figures.py`: every text value is scanned for figures that read as derived - a total (*sum*,
    *total*, *combined*, an addition written out), an average, a change (`+44 %`, *up 44 %*, beside `4.1 to 5.9`),
    a share (`70 % of …` beside `14/20`) and equations (`44 % = 5.9 / 4.1 - 1`) - and each is compared with what the
    deck's chart series, metric trends, cost and table columns and `facts` give. A figure that matches none but is
    close to one (a slip, not another quantity) is a `spec warning: figure: …` (exit code unchanged); `lint_deck.py`
    reports `figure_mismatch` on the built deck from the charts' data and the text (a tile's card is one context).
    A table's *Total* row is checked against its column.
  - Deck-level `facts` (named numbers from the brief) and figure tokens: `{sum}`, `{total}`, `{average}`,
    `{change}`, `{share}`, `{first}`, `{last}`, `{count}` compute from the metric's trend, the slide's chart series
    or cost rows, or the big number's share; `{sum:revenue_q}` from a fact list, `{name}` a single-number fact. A
    token with nothing to compute from is a spec error. `--plan` lists the facts.
  - `CONTENT.md` *Compute derived figures, never by hand*; `BUILDER.md` *Computed figures*; `SKILL.md` start-here
    and anti-pattern rows.
- **Rough edges from round 4:**
  - `kicker_title_overlap` in the LibreOffice render: LibreOffice draws a theme font that is not installed
    (Georgia, Segoe UI on Linux) with a wider substitute, so a title measured as one line took two and grew up into
    its kicker while lint and the build passed. `kMeasure.Substitute` asks fontconfig which face that is;
    `LooseLines` counts lines in the wider of the two. The builder makes both renderers wrap a title alike (up to
    4 pt smaller, or a narrower balanced box) or reserves room for the longer one; lint's kicker check uses the
    same count; a statement's claim box is sized for it too. Checked by rendering 240 two-line titles in 3
    directions with `render_lo.py`: no kicker within 8 pt of a title (13 of 20 collided before in Georgia decks).
  - `kpi` takes 2-6 metrics (two wide tiles), `kpi_chart` 1-4. A count outside a pattern's range is a spec error
    that names the pattern that fits ("one number is a 'big_number' slide …").
  - The email body is measured by each paragraph's real wrapped height (in the wider of the body font and its
    substitute), not a fixed slack per paragraph, so shortening a paragraph clears the overflow report.
  - Tile trends are never tiny: with no room for bars at least 72 pt tall (a `decision` below the tiles), the
    trend becomes the tile's note (`Q1 4.1 → Q4 5.9`) and a `TREND (…)` line in the speaker notes.
  - `timeline` without dates draws undated sequential stages (numbered badges on the rail), so "what happens next"
    needs no invented "Step 1 / Step 2" dates; a timeline with some dates missing is a spec error.
  - A `statement` with `points` has its kicker (above the claim, as wide as the claim's column).
  - `build_deck.py --slides 1,3-4` builds only those spec slides, with the deck's theme, page numbers and section
    kickers, reporting spec mistakes only for them - the showcase-first step from the full spec; documented in
    `SKILL.md`'s unattended rule and `CONTENT.md`.
- Schema regenerated (`facts`, optional timeline `date`, new metric counts); self-test 153 checks.

- **Data shown as data** (blind benchmark round 3 ranked the skill first overall, but its weakest criterion was
  data presentation, 6.3 vs 7.7: "retention slide has no chart, tiny unlabelled bar glyphs, the ask slide is
  text-only, sparse slides, vague targets"):
  - A `kpi` metric with a `trend` (on a slide of up to four metrics, no decision) becomes a native column chart in
    the metric's own card, with data labels and `trend_labels` as categories; a before/after (churn 1.8 → 1.2) is
    a two-value trend. `kpi_chart` without `categories`/`series` charts a metric's trend. `"trend_chart": false`
    opts out.
  - Tile trends are labelled bars: first and last value above, first and last period (`trend_labels`) below, at
    the 24 pt label floor; the trend takes the tile's spare height.
  - `figure` on a closing `statement` with `decision`: the number the ask moves (or its cost) in a tile beside
    the decision box; owner and date move into the box.
  - `big_number`: a share (`41` + `%`, `14/20`) gets a dot grid beside it (`visual`: `dots` / `bar` / `none`);
    `points` add supporting facts under the caption.
  - `statement`: `points` (1–3) become numbered cards beside the claim; without them an accent bar anchors the
    claim and its support, centred on the slide.
  - Spec warnings (exit code unchanged) for a `metrics` target with no number, percent, date or comparison, a
    monthly timeline that skips one month, and a statement or big number with only one line of support;
    `lint_deck.py` adds `target_not_measurable`.
- **Rough edges from round 3:**
  - Kicker and title are one measured block: a two-line title's box grows down and the title shrinks until its
    ink (at the loosest renderer's line height) clears the kicker; lint `kicker_title_overlap`.
    `headline_too_long` now measures the title in its box (more than two lines; three for display titles)
    instead of counting 55 characters. Balanced titles also check the renderer's width (no widow at the edge).
  - Number + unit is glued in titles too (`44 %` on the cover), for `%`, `pt`, `k`/`M`/`B`, `kSEK`, `USD` …
  - No silent overflow: lint `text_overflow` now also fires when a text box that starts on a card or frame runs
    past its bottom (the email body, a risk card); the builder lints its own output and reports every
    `text_overflow`, `kicker_title_overlap` and `tile_text_below_floor` as `fit:` (exit 3).
  - `fix_deck.py` without `--out` / `--in-place` / `--dry-run` (or with no file) prints a one-line usage hint and
    exits 2; the call is documented in `SKILL.md` and `BUILDER.md`.
  - Deck-level `"sources"` fills the notes of every content slide without its own (`["the brief"]` is fine), so
    `figure_without_source` does not fire when the brief is the only source.
  - Tile labels, notes and trend figures never go below the 24 pt label floor (they used to shrink silently);
    what does not fit is reported; lint `tile_text_below_floor`. The decision box is measured once, so an
    executive summary no longer reserves room for a second line it does not need.
  - Notes `assumptions` (written as `ASSUMPTIONS:`, shown by `--plan`); `CONTENT.md` points the no-invented-facts
    rule at it and adds *Success has a number*.
- Schema regenerated; `--plan` shows assumptions, the deck's sources and spec warnings; `BUILDER.md`,
  `DESIGN.md`, `CONTENT.md`, `AUDIT.md`, `SKILL.md`, the sample spec and `sample-deck.png` updated; self-test
  136 checks.
- **A designed visual system in `build_deck.py`** (a blind benchmark ranked the skill first overall but last on
  design: "grey boxes everywhere, no footers or page numbers, sparse closers"). Every content slide now has a
  kicker label above the title (`kicker`, default from the section's eyebrow; `"kickers": false` deck-wide), a
  footer and page number (`footer`, `page_numbers` deck fields; not on title or section slides). Cards share one
  language in all 20 directions: a tint of the theme with an accent edge, the highlight filled with the accent;
  KPI values and targets in the accent. Covers and section dividers are full panels in the text colour.
- **Decisions and closers:** `decision` (+ `decision_label`) on `kpi` (an executive summary), `statement` (the
  designed close, with `owner` and `date`) and the new `next_steps`.
- **New patterns:** `metrics` (metric, baseline, target in the accent, optional owner and date, a stop/go `rule`)
  and `next_steps` (numbered actions with a date and an owner). The sample spec shows all 21 patterns.
- **Trends in tiles:** `trend` on a `kpi` / `kpi_chart` metric draws its series as small bars, so a before/after
  reads as a trend.
- **Wasted space:** short statements are larger (up to 88 pt) and sit in the optical middle; five-step processes
  are numbered full-width rows; step cards are as tall as their text, the text centred.
- **No unwanted wraps:** numbers and units joined by a no-break space (also in body text: `41 %`); values, chips
  and dates measured with a margin for wide glyphs (`kMeasure.SafeWidth`; a Unicode minus no longer wraps);
  risk chips as wide as their longest word; titles and decisions balanced so no lone word sits on the last line
  (`kMeasure.LineWords`). `kMeasure.Wrap` no longer breaks at a no-break space.
- **`lint_deck.py`:** new `unwanted_wrap` (a short single-line role - value, chip, label, number - that wraps in
  its box) and `title_widow` warnings; `weak_focal_hierarchy` no longer fires on the builder's own layouts; the
  footer, page number and kicker do not count toward the word budget; `metrics`, `next_steps` and decision slides
  get their own budgets.
- **`SKILL.md`:** showcase-first says what to do on an unattended run (build the opener and one detail slide,
  look at the renders yourself, proceed, say so in the summary).
- Schema, `--plan` (shows kickers, the footer and decisions), `BUILDER.md`, `DESIGN.md` and the self-test
  (113 checks) cover all of it. Existing specs build unchanged apart from the new look.

## 2.1.0

- **`build_deck.py` fills the slide.** Every pattern lays its content out over the whole body area: KPI tiles,
  compare and risk cards take the full height, timelines sit on the slide's middle, bullets of up to four short
  items become full-width bands, and sibling boxes share one text size. Text grows up to a ceiling per role
  (bullets 44 pt, card points 40, details 36, KPI values 120 on one line) and nothing of four or more words is set
  below the 27 pt Full HD floor. Fixes from a blind benchmark (October 2026), where the skill's decks were judged
  sparse and small: process/timeline details were 24 pt (`body_below_floor` on specs within the limits); a
  highlighted step's number sat in the chevron's notch (it is now inside the arrow, clear of the notch); `compare`
  headings had no limit (now 40 characters, 24 with three columns, checked before building); content sat in the
  top half of the slide.
- **Five new patterns:** `email` (a mocked message - from, to, subject, body, attachment - with numbered callout
  markers and notes), `kpi_chart` (two to four KPI tiles beside a native chart), `cost_table` (rows with an automatic
  total row, the total large beside it, an optional note), `quiz` (lettered options; the answer in the notes, or on
  an extra answer slide with `"reveal": "slide"`) and `risks` (cards with likelihood and impact chips and the
  mitigation). Schema, `--plan`, limits, docs and self-test cover them; the sample spec shows all 19 patterns.
- **Speaker notes and facts:** the builder lists every slide whose spec has no notes; `CONTENT.md` adds *Every
  slide gets notes; never invent facts beyond the brief* (assumptions marked `Assumption:` in the notes) and *The
  ask states its reasons and its cost*, linked from the core rules and the anti-patterns table.
- **`lint_deck.py`:** `word_budget` is per pattern on decks `build_deck.py` made (bullets 30, compare 32, process
  36, email 130, risks 64 …; `--budget` scales them); `figure_without_source` skips the cover and section dividers;
  `repeated_word` looks at display type only (≥ 45 pt on Full HD), not grown body text.
- **Contact sheets on any OS:** `render_lo.py --sheet` writes the renders plus `contact.png`; `contact_sheet.py
  --renders <folder>` builds a sheet from renders already on disk (`--file` still renders through PowerPoint).
- **`fix_deck.py --in-place`** fixes the input itself after keeping the original as `<deck>.pptx.bak`.

- **PowerPoint Live, round 3:** a **Rehearse** view that drives the real slide show (`powerpoint_slideshow`:
  start/next/previous/black/end/state) with notes, next slide, elapsed and per-slide timers and ahead/behind against
  the timing markers; a **talk-length meter** (markers, else notes or visible words at 130 wpm; per slide and section
  in the sorter, a bar against a remembered target in the Storyline; `deck_outline` gains `visible_words` and the
  estimates); a **Design** gallery previewing the slide in six directions from a copy (`design_previews`) and
  `powerpoint_apply_direction`; a **Theme** panel (`theme_info`, `powerpoint_set_theme`) with editable swatches,
  fonts and contrast pass/fail; **layout variants** Claude makes as tagged hidden slides
  (`powerpoint_layout_variants`), compared in a strip and kept with `powerpoint_choose_variant` or dropped with
  `powerpoint_discard_variants`. Every change saves a version first.

- PowerPoint Live: code run through `powerpoint_run` that closes the deck no longer halts
  the server - the result says `"deck_closed": true`; a Save As is followed to the new file name.
- **One error-handling and code style for all Python** (`scripts/kShared.py`): every method guards on
  `kS.ErrorMode`, wraps its body, reports to `kS.GlobalErrorHandler` and returns a safe default; the first error
  halts the run (PowerPoint Live: Resume). Expected states raise `ToolInputException` / `ToolReportableException`.
  k-prefixed classes, PascalCase, no lambdas or nested functions. `tools/check_kpattern.py` enforces it in the
  self-test and CI. Reported errors can be offered to the support flow (`KPS_ERROR_WEBHOOK`).
- **Error reports work out of the box:** with the person's yes, a report now goes to a public error relay
  (`kErrorReport.EstateUrl()`), which carries no key and cleans and rate-limits what it passes on.
  `KPS_ERROR_WEBHOOK` still overrides the address. A refused report says why (too many, too large, not in the
  expected form), and each field is cut to the length the relay accepts.
- **PowerPoint Live face-lift:** one design system across all four views (tokens, light/dark, icons, chips,
  segmented tabs, switch, empty states), narrow-panel layout, keyboard and screen-reader labels.

- **PowerPoint Live, round 2:** change highlights; lint findings drawn on the slide with live one-click fixes
  (`powerpoint_fix`); before/after slider; point at a shape or area and ask Claude (`ui/message`); a version saved
  before every change with a History view and `powerpoint_restore`; slide sorter multi-select, hide/unhide and
  section add/rename/delete (`powerpoint_sections`, `powerpoint_hide`); a Storyline view of the titles; an
  accurate (Save As) preview toggle.

- **No third-party PowerPoint server any more:** Windows mode drives PowerPoint directly through COM
  (`pywin32`) with the skill's own scripts. `powerpoint-mcp` and every reference to its tools are removed;
  `reference/SETUP.md` is rewritten (install uv, verify with `selftest.py --com`).

- **PowerPoint Live (`mcp-app/`):** the skill's own MCP server for Windows — open, run Python against and show
  slides — with an MCP App view that shows the current slide live as Claude, a script or a person changes it.
  A slide sorter view groups thumbnails by section and rearranges slides by drag and drop. Registered by the plugin.

## 2.0.0

- **`scripts/fix_deck.py`:** repairs what `lint_deck.py` finds mechanically — empty placeholders, text below the
  floor, overflowing boxes, stretched pictures (resized, or cropped with `--crop-photos`), missing chart/table alt
  text, Office default chart colours, top/bottom legends, Accounting axis formats. Writes a copy, then re-lints.
- **Spec schema:** `scripts/spec.schema.json` (generated by `build_deck.py --print-schema`) for editors and
  agents; spec errors now name nested typos (`'lable' in metrics/2`). `--plan` prints the slide plan without
  building.
- **Plugin packaging:** `.claude-plugin/plugin.json` and `marketplace.json` — install with `/plugin`.

- **Text overflow, any OS:** `scripts/_measure.py` wraps text with real font metrics (or metric-compatible twins:
  Carlito for Calibri, Liberation for Arial/Times) — 24 of 24 test boxes matched LibreOffice's line count.
  `lint_deck.py` adds `text_overflow`, `text_shrinks` and `word_breaks`, and uses the grown height of
  "resize to fit" boxes for overlap and off-slide checks. `build_deck.py` shrinks text to fit (never below the
  floor) and exits 3 with a list of anything that still doesn't fit.
- **`scripts/harvest_edits.py`:** manifest → harvest → restore keeps people's edited, added and deleted slides
  (with pictures and charts) across a rebuild; a plain re-save is not an edit.
- **`scripts/read_deck.py`** (any OS) replaces `bulk_read.py`: ids, layouts, shapes with positions and sizes,
  charts, tables, notes; `--text` outline. **`audit_deck.py` is retired** — `lint_deck.py` covers it on any OS.
- `lint_deck.py`: `figure_without_source`; group shapes measured in slide coordinates; text on photos no longer
  misreported; table cell contrast; `--fix` matches by shape id.
- `build_deck.py` fixes: CMYK and EXIF-rotated photos, pie slices labelled and shaded, line series shaded,
  template mode keeps the template's size and drops subtitle placeholders, YAML numbers, ragged tables and unknown
  highlights rejected, loose notes accepted, no temp files; quiet card colour chosen per direction so muted text
  keeps 4.5:1 (12 of 20 directions failed before).
- `render_lo.py` numbers renders by slide (hidden slides skipped, not renumbered); `diff_renders.py` reports
  size changes and pairs names case-insensitively; `extract_theme.py` reads .potx in memory.
- Docs: every size example converted to Full HD (1440 × 810).

- **`scripts/build_deck.py`**: builds a deck from a JSON/YAML spec — 14 patterns (title, section, statement,
  big number, KPI, bullets, compare, process, timeline, quote, chart, table, image, 2×2 matrix), per-pattern
  limits checked before building, a design direction written into the theme or a company template, native
  charts with one highlighted finding, generated alt text, structured speaker notes, stable slide ids.
  `--lint` lints the result. Sample spec in `examples/spec/`.
- **20 design directions** (`scripts/directions.json`, written for this skill) and **reference/DESIGN.md**
  (Full HD type scale, spacing, chart and table defaults); **reference/BUILDER.md** (spec format).
- **Font sizes scale with slide width:** the 18 pt body floor is 27 pt on Full HD (1440 pt) slides, in
  `lint_deck.py`, `audit_deck.py` and the docs. The same text is two-thirds as big on a wider slide.
- `lint_deck.py` looks behind text boxes for the card or band they sit on when checking contrast, and
  measures rotated shapes as drawn.

- `scripts/lint_deck.py`: lints a deck from the file alone, on any OS — titles, body floor (with
  `--room-depth`), bullets, off-slide shapes, overlaps, empty placeholders (`--fix`), colour count, contrast,
  alt text, stretched pictures, chart palette/title/labels, notes, duplicate titles, font drift. JSON output.
- `scripts/extract_theme.py`: theme colours, fonts, layouts and placeholders from a .pptx or .potx; `--markdown`
  writes a brand-spec skeleton. New *Building from a template* section in LAYOUT.md.
- `scripts/render_lo.py` (LibreOffice renders) and `scripts/diff_renders.py` (before/after diffs with heat maps).
- `lint_deck.py` phase 2b: theme-aware contrast (theme colours, lumMod/tint, slide/layout/master background,
  WCAG large text = 18 pt or 14 pt bold) and 20 more codes — emoji icons, lorem ipsum, truncated text, centred
  long body, wide measure, tiny click targets, shadow overuse, off-palette fills, accent overload, saturated
  gradients, repeated words, weak focal hierarchy, grid monotony, stock imagery, default-font-only, and chart
  legend/ordinal-colour/accounting-format/label-collision checks. `extract_theme.py` reads every master's theme.
- Self-test grows to 34 checks without PowerPoint (36 with `--com`). Rule thresholds partly follow the author's PowerPoint add-in.
- Before/after example now uses a real title placeholder and chart alt text (lint-clean).

## v1.0.0 — 2026-10-07

- Renamed `configuring-powerpoint-mcp` → `building-powerpoint-decks`; repo renamed to `claude-powerpoint-skill`.
- Split into a short `SKILL.md` plus `reference/`, with a start-here table and ten core rules.
- Helper scripts (`scripts/`): audit, bulk read, render via Save As JPEG, contact sheet, notes/handout PDF,
  word-break check, slide-size check, cover-crop, backup snapshot, and a self-test (22/22 on Windows).
- CI: script compile, docs link/anchor/size check, self-test, eval format check. Trigger evals.
- New guidance: `mcp<2` startup fix, embedded-font rendering, keeping hand edits, slide size, cropping, deck
  audits with ~40 defect codes, presenter prep, animation, video compression, Veo production lessons, claim
  titles, cognitive load, notes structure, sensitivity labels, building without COM.
- Fixed: `export_pdf.py` on Windows (pywin32 `PrintRange` trap).
- Before/after example with a native, editable chart.

## 2026-05

- First public version (`configuring-powerpoint-mcp`).
