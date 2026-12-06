# Word manuscript format specification

**Basis**: a published reference manuscript docx from the research group (dissected 2026-09-10; every rule below was measured from it).
**Applies to**: manuscripts generated from md into Word in the reference-manuscript style (md → Word automatic pipeline).

---

## 1. Page setup

| Item | Rule |
|---|---|
| Paper | A4 (11906 × 16838 twips) |
| Top/bottom margins | 1440 twips = 2.54 cm |
| Left/right margins | 1800 twips = 3.17 cm |
| Header/footer distance | 851 / 992 twips |
| Header/footer content | none (the reference manuscript used none) |

## 2. Body text

| Item | Rule |
|---|---|
| Western font | Times New Roman |
| CJK font | Chinese builds (CJK detected in prose): SimSun as eastAsia font; English builds: eastAsia=TNR and Word falls back for the odd CJK character (rule added 2026-12-05) |
| Size | 10.5 pt (五号, sz=21) |
| Line spacing | double (line=480, lineRule=auto) |
| Alignment | justified (jc=both) |
| First-line indent | 210 twips (1 character, firstLineChars=100) |
| Title block | Paragraphs between the `#` title and the first `##` heading (author line, affiliations, corresponding-author line): **no first-line indent, left-aligned** (added 2026-12-06; with the body indent the wrapped second line of the author list started flush left). E-mail links are plain text: Hyperlink character style = black, no underline (pandoc's default is blue accent1). |

## 3. Headings

| Level | md level | Rule |
|---|---|---|
| Title | `#` | TNR 12 pt bold, double-spaced |
| Level-1 heading (1. Introduction) | `##` | TNR 12 pt bold, before 240 twips, double-spaced, left-aligned |
| Level-2 heading (2.1 …) | `###` | TNR 10.5 pt bold, before 240 twips, double-spaced, left-aligned |
| Level-3 heading (3.1.1 …) | `####` | TNR 10.5 pt bold italic, before 240 twips, double-spaced, left-aligned (added 2026-12-05; the reference manuscript had no fourth level, italic distinguishes it from `###`) |

Numbers are written inside the heading text (`## 1. Introduction`); Word auto-numbering is not used. The reference-fence heading is `References` for English builds and `参考文献` for Chinese builds.

## 4. Figures and captions

- **Figures**: own paragraph, horizontally centered. Width rule (added 2026-09-17, `size_images` post-pass): prefer the physical size computed from the image file's own DPI metadata (= pixels ÷ DPI, i.e. the size set in Illustrator); if the physical width exceeds the text block (14.65 cm), scale proportionally down to fit; **images without DPI metadata fall back to pandoc's default behavior (96 dpi assumption → full column width)**. So when exporting from Illustrator always use "Export As" and fill in an explicit ppi (e.g. 300) so the physical size lands in the file; "Save for Web / Export for Screens" discards it. In md you can also force a width with `![](path){width=8cm}` (pandoc-native, takes priority over DPI).
- **Captions**: one paragraph below the figure, format `Figure N. text`; body 9 pt (sz=18), no first-line indent, justified.
- **Bold caption labels**: the leading `Figure N.` (or `Figure N`, number plus the following period) in captions is **bold**, the rest not; `Table N.` labels likewise.
- **Inline math in captions**: must match the caption body size (9 pt). OMML math runs do not inherit caption sizes natively; the pipeline force-inserts `w:sz=18` into every `m:r` inside captions.
- **First occurrence in body bold**: the **first** reference to each figure number in body text (`Fig. N` / `Figure N` / `Figs. N–M`) is bolded; later occurrences are not; a range `Figs. 4–6` counts as first occurrence of 4, 5 and 6. Table references are not bolded for now (enable if needed).
- md style: the image line's alt stays empty (`![](./figures/xxx.png)`); the caption is a separate plain paragraph hand-written as `Figure N. ...`; the md needs **no** manual bolding anywhere (label bolding and first-occurrence bolding are both handled by the pipeline).
  The pipeline already disables implicit figures with `-f markdown-implicit_figures`, so alt text never becomes a duplicate caption.
- Label variants recognised (2026-12-05): `Figure N.`, `Fig. N`, `Table N.`, and the Chinese forms `图 N` (bold label, no period) and `表 N.`; SI numbering `Fig. S1` / `图 S1` / `Table S1.` is recognised everywhere (captions, label bolding, first-occurrence bolding, equation numbers `(S1)`). First-occurrence bolding keys `S1` and `1` as different figures.

## 5. Tables and table captions

- **Table captions**: one paragraph above the table, format `Table N. text`, same style as figure captions (9 pt, no indent), and it **keeps with the table** (`keepNext`, so the caption never stays behind on the previous page).
- **Tables** (user ruling 2026-12-06, replacing the earlier full grid): horizontal rules only — top, bottom and between rows, 0.5 pt single (`w:left/right/insideV = nil`); cell text **and math runs** uniformly 9 pt (小五, sz=18); cell paragraphs single-spaced with no before/after spacing; cell margins 30 top/bottom / 80 left/right twips. **Column widths are fitted to content by the pipeline** (`fit_table_widths`, user request 2026-12-06 "列与列分布均匀"): per column, hard = longest unbreakable token (data cells never wrap), want = min(content width, 3.2 cm) + margins; when the columns leave spare room the spare is split equally across columns (widths converge), when they overflow only the soft part is shrunk; the table is written as fixed layout with `tblW` 8306 dxa, matching `gridCol`s and a `tcW` in every cell (pandoc's self-closing `<w:tcPr />` is replaced, never duplicated). The md separator-line dash counts no longer influence widths. **Spacing after tables** (user request 2026-12-06 "表格和文本段之间的距离太窄", refined the same day: the caption's own before/after spacing must stay untouched): the first paragraph after a table (unless it is a heading) gets `before=200` twips on top of the body double spacing (`table_spacing`, knob `TBL_GAP_AFTER`); the caption keeps the plain body spacing above and below.
- The reference manuscript itself has no tables; the table rules are this project's own addition.

## 6. Equations

- Display equations: Word-native OMML (Cambria Math); **equation centered, number `(n)` flush right** — implemented with paragraph tab stops (center tab 4153 twips, right tab 8306 twips), equation and number separated by a tab, paragraph left-aligned. The pipeline strips pandoc's `oMathPara` wrapper (down to bare `m:oMath`, matching the reference manuscript) and extracts the number from inside the math into a TNR 10.5 pt text run at the right tab.
- The md source keeps the standard LaTeX `\tag{n}`; the pipeline performs "number extraction + tab-stop layout" automatically at generation time (pandoc silently drops `\tag`, so it can never be relied on directly).
- Inline math `$...$` follows the body text, no special handling (captions are the exception, see §4). One exception: the Gordon–Schowalter square `\overset{\square}{…}` — pandoc emits U+25AB (white **small** square), which looks tiny in Word; the pipeline swaps it for U+25A1 and sets that limit run to 14 pt (`SQ_SZ_PT2 = 28`, one knob to enlarge further).
- **Keep-together rules** (user ruling 2026-12-06, all automatic): a figure paragraph carries `keepNext` so it never separates from its caption; every caption carries `keepLines` (no caption split across pages) and table captions additionally `keepNext`; every table row carries `cantSplit`, and all paragraphs of every row except the last carry `keepNext`, so a table stays on one page together with its caption. Long tables (more than one page) would need this relaxed per table — none so far. Image paragraphs use single line spacing with no before/after spacing (double spacing would make the line twice the image height and push the caption to the next page).
- **Landscape full-page figure** (user ruling 2026-12-06): mark the image in md with `{.landscape}`, e.g. `![](./figures/云图阵列_eps05.png){.landscape}`. The pipeline then (1) rotates the media file itself 90° counter-clockwise (lossless PNG, DPI kept — the source file is a landscape figure saved rotated clockwise), (2) sizes it to the landscape text box (width ≤ 24.6 cm, height ≤ 11.6 cm so the caption fits underneath), and (3) wraps image + caption in their own landscape section: a **1 pt empty paragraph carrying the portrait `sectPr` is inserted before the image, and a 1 pt empty paragraph carrying the landscape `sectPr` after the caption** (never on a text paragraph: Word treats the last line of a paragraph that holds a section break as a non-final line and justifies it — user report 2026-12-06); landscape page = A4 16838 × 11906, margins rotated: top/bottom 1800, left/right 1440. Result: one landscape A4 page with the figure on top and its caption below, text resumes on the next portrait page. The marker is stripped before pandoc; the md stays readable.
- Equation fonts must stay Cambria Math; any document-wide font replacement skips `<m:oMath>` regions.

## 7. Generation pipeline

```
# Scripts ship with the word-standards skill (skill-path\scripts\); run from the manuscript directory
python <skill-path>\scripts\_rebuild_word.py input.md output.docx
```

The pipeline performs: `\tag` preprocessing → ```reference fenced block → `## References` heading + entry paragraphs → styling on top of pandoc's default reference.docx (every rule above) → pandoc conversion (implicit figures off) → post-processing (captions 9 pt, images centered, **image widths from DPI metadata**, equation right-tab layout, table gridlines, **EndNoteBibliography style on reference entries**) → verify-before-write → overwrite the target (if Word holds the file, output goes to `-new.docx`).

**Caution**: regenerating straight from md loses manual edits made in Word. If the file was only edited in Word and needs in-place formatting (the three items TNR / image centering / table gridlines), use instead:

```
python <skill-path>\scripts\_fix_docx_format.py target.docx
```

## 8. Verification checklist (auto-checked after every build)

The counts below are a snapshot from one real manuscript's build. Since 2026-12-05 the gate derives the expected counts from the md being built (captions = bold-start caption lines + `Table/表 N.` lines, display equations = `$$` pairs, numbers = `\tag{`), adds two checks — eastAsia font matches the build language, `Heading4` styled when the md has `####` — and fails when an equation paragraph carries body text beside the number (insert a blank line after the closing `$$` in the md).

- [x] XML well-formed (minidom parses) + pandoc read-back parses
- [x] all 9 images centered
- [x] all 8 tables gridded
- [x] all 17 figure/table captions at 9 pt (9 figure + 8 table; body sentences like "Table N compares…" must not be touched)
- [x] all 17 `Figure N.` / `Table N.` labels bold
- [x] every inline-math run inside captions at 9 pt
- [x] 20 display equations: 17 numbers extracted to the right tab, `oMathPara` wrappers reduced to zero
- [x] first in-text figure/table references bolded (7 in that manuscript: Fig. 1, Fig. 2, Fig. 3, Figs. 4–6, Fig. 7, Figure 8, Fig. 9)
- [x] Cambria Math font damage: zero
- [x] A4 margins correct (left=1800, top=1440)
- [x] References: 57 entries each an own paragraph with the EndNoteBibliography style (10 pt / double-spaced / no indent), no code-block residue

## 9. References

> Extracted from the reference manuscript's References section (parsed 2026-09-12; its entry style is EndNoteBibliography — TNR 10 pt, double-spaced, no first-line indent).

| Item | Rule |
|---|---|
| Heading paragraph | text `References`, treated as `##` (TNR 12 pt bold, before 240, double-spaced — same as §3 level-1 headings) |
| Entry paragraph style | EndNoteBibliography: TNR **10 pt** (sz=20), double-spaced (line=480 auto), no first-line indent, justified |
| Entry text | `[N] A. Author, B. Author, Title, J. Abbrev. Vol(Issue) (Year) Pages.` |

Text-format details (entry assembly is carried by the academic-markup skill's `lib/format-reference.mjs`):

- The number `[N]` is followed by a **space** (not a comma); N follows first-occurrence order in the body.
- Authors: surname first, initials after (`L.S. van Hazendonk`, `B.P. Croom` style, initials run together), comma-separated, all listed; >10 authors → first 3 + `et al.`.
- Journals use ISO 4 abbreviations (`Addit. Manuf.`, `J. Non-Newton. Fluid Mech.`, `Bioact. Mater.`).
- Volume/issue/year/pages: `36 (2024) 102014.`; the issue hugs the volume without a space `3(2) (2018)`; without pages, stop at `(2026).`.
- **No DOI/URL output** (the reference manuscript contains none throughout).

md style: the bibliography stays inside the ```reference fenced block (the academic-markup `refs` step's contract format, idempotently renumberable); `_rebuild_word.py` converts the block into `## References` + entry paragraphs at build time (blank lines between entries inserted by the script) and applies the EndNoteBibliography style to the entries.
