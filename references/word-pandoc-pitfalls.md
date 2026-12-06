# Word generation pitfalls (the full collection)

**Scenario**: a manuscript written in Chinese md, translated into English md, then built into Word styled after the research group's reference manuscript.
**Toolchain**: pandoc 3.x + Python 3.12 (zipfile reading and writing the docx XML directly).
**Reusable scripts** (shipped in this skill's `scripts\`): `_rebuild_word.py` (full md→docx pipeline), `_fix_docx_format.py` (patches three formatting items in place on a hand-edited docx).

## 1. Pandoc-layer pitfalls

### 1.1 `\tag{n}` silently dropped
pandoc/texmath **silently discards** `\tag{1}` when converting to OMML — no error, no trace, the equation renders fine, only the number is gone.
**Countermeasure**: before generating, replace `\s*\\tag\{([^}]+)\}` with `\\qquad\\text{(\1)}` so the number rides inside the equation's right end. The md source keeps the standard `\tag` spelling untouched.

### 1.2 Implicit figures: `![non-empty alt](img)` generates duplicate captions
For an image in its own paragraph with non-empty alt, pandoc auto-generates a figure **with a caption built from the alt text**, duplicating the hand-written caption.
**Countermeasure**: convert with `-f markdown-implicit_figures`; leave image alt empty in md.

### 1.3 `$1` vs `\1`: Python and PowerShell backreferences differ ⚠️ the biggest trap
Python `re.sub` backreferences are `\1`/`\g<1>`; PowerShell `-replace` and JS use `$1`. Carrying the PowerShell habit into Python outputs the **literal `($1)`** — 17 equations all failed to parse (caught only because pandoc happened to warn `unexpected "}"`).
**Countermeasure**: when writing regex across languages, run a minimal example first and check the replacement output.

### 1.4 The reference.docx mechanism
pandoc inherits **style definitions and sectPr (page size and margins)** from `--reference-doc`, but the body content structure is still decided by the writer. The correct play: `pandoc --print-default-data-file reference.docx` to get the default template → edit its styles.xml (docDefaults + the individual style blocks) and document.xml's sectPr with a script → convert using it. Editing the body XML is worse than editing the style sheet.

### 1.5 Chinese filenames in image paths are fine
`![](./figures/黏性主导状态仿真形貌相图.jpg)` works directly, provided pandoc runs **in the manuscript directory** (relative paths + `--resource-path=.`). Note the `./figures/` prefix; jpg or png on disk both work.

## 2. OOXML / regex-layer pitfalls

### 2.1 Attribute groups must be optional: `<w:p(?: [^>]*)?>` not `<w:p(?: [^>]*)>`
OOXML tags may or may not carry attributes (`<m:oMath>` vs `<m:rPr w:rsidR=...>`). Omitting the `?` on `(?: [^>]*)` turns it into "at least one attribute required" — zero matches on 586 bare `<m:oMath>` with no error whatsoever. This once nearly replaced every Cambria Math with TNR.

### 2.2 Equation fonts are a minefield
OMML math runs depend on `w:ascii="Cambria Math"`; the moment a document-wide font replacement touches a math region, rendering breaks.
**Countermeasure**: split document.xml on `<m:oMath...>...</m:oMath>`, do the rFonts replacement **only outside**; verify the `Cambria Math` count is identical before and after.

### 2.3 Detect display equations by `<m:oMathPara`, not by "no text after tag-stripping"
Display equations are wrapped in `<m:oMathPara>`; the "empty plain text" test fails — the content of `\text{(n)}` stays in `m:t`, leaving `(n)` behind after stripping. Inline equations are bare `<m:oMath>` — exactly the discriminator.

### 2.4 Caption detection must use adjacency, not text prefixes
A body sentence like "Table 6 compares this material point…" also matches `^(Figure|Table)\s+\d+`. Correct criteria:
- figure caption = starts with `Figure N` AND the **previous non-empty block** is an image paragraph (contains `<w:drawing` and has no text of its own);
- table caption = starts with `Table N` AND the **next non-empty block** is a `<w:tbl>`.

### 2.5 Where `w:jc` goes inside pPr
Schema order: pStyle → … → spacing/ind → **jc** → … → rPr. Inserting jc at the head of `<w:pPr>` violates the order and Word may report "unreadable content". Safe method: if pPr contains `<w:rPr>`, insert before it; otherwise append at the end of pPr.

### 2.6 A docx is just a zip: edit the XML with Python zipfile
No python-docx needed: read every entry → modify `word/document.xml`, `word/styles.xml` → repackage. Everything other than the deleted/edited entries (images etc.) is written back verbatim with writestr.

## 3. Engineering practice

### 3.1 Verify before overwriting (saved us twice)
Flow: **temp copy → verify → os.replace onto the original**. Verification items depend on content, e.g.: image-centering count / table-border count / caption-style count / equation-alignment count / Cambria Math count unchanged / sectPr margins present / pandoc read-back parses. Two real bugs (math font wrongly replaced; equation numbers corrupted) were both stopped by this gate — no user file was ever polluted.

### 3.2 Word file locks
An open Word document leaves a `~$xxx.docx` lock file, and `os.replace` then raises `PermissionError`. Countermeasure: catch it, write to `xxx-new.docx` instead, and tell the user to close Word — never fail silently or force-delete the lock.

### 3.3 Regenerate-from-md vs patch-in-place — you need both paths
- The user **hand-edited the Word file** → in-place patch only (`_fix_docx_format.py`); regeneration loses the edits;
- The user wants a **fresh build from md** → full pipeline (`_rebuild_word.py`).
Ask first, or check the `~$` lock file to see whether the document is being edited.

### 3.4 Inline Python one-liners inside PowerShell are quote hell
Python code inside a double-quoted PS string gets eaten by the PS parser (`[`, `<`, quote escaping) with bizarre errors. Anything beyond one or two lines goes into a `.py` file, always.

### 3.5 The reference-doc dissection playbook (copying the format of a docx you like)
With zipfile, read `word/document.xml` + `word/styles.xml` + `word/theme/theme1.xml` and inspect in order:
1. `<w:sectPr>`: paper, margins;
2. `<w:docDefaults>` + the Normal style: default font and size (note: theme fonts require digging into theme1.xml's minorFont);
3. Survey the first 40 body paragraphs: each one's style/jc/ind/spacing/sz + a text preview → line spacing, indents, headings and caption conventions fall right out;
4. Run-level `w:rFonts` statistics (a Counter) → the fonts actually used (one case: 1243 TNR runs, while docDefaults' theme font was a decoy);
5. Caption placement (before/after the figure) and equation numbering style (oMathPara jc; number inside the math or in text).

## 4. Second round of pitfalls (equation layout + caption rules)

### 4.1 String concatenation truncates the raw prefix: in `r'...\1' + X + '...\2'` the second segment becomes a plain string ⚠️
When the replacement string is built by concatenation, only the first segment carries the `r` prefix: `r'\1<w:rPr>' + CAP_SZ + '</w:rPr>\2'` — the trailing `\2` is octal-escaped by the plain string into a `\x02` control character, destroying XML well-formedness. Same family as 1.3's `$1`/`\1` but sneakier: **every feature-count verification still passes** (the `<m:r><w:rPr>` prefix matches fine); only XML parsing exposes it. Every concatenated segment must be `r''`.

### 4.2 OMML math-run sizing is a separate mechanism
A math run's style attributes live in **`m:rPr`** (`m:sty`, `m:nor`, …), not `w:rPr`; pandoc-generated `m:r` often lacks `w:rPr` entirely → math inside captions does not inherit 9 pt. Fix: insert `<w:rPr><w:sz …/></w:rPr>` into every `<m:r>` inside captions (schema requires w:rPr **before** m:rPr). Lesson: regexes written against `w:rPr` do nothing to math runs — dump the actual XML shape first, then write.

### 4.3 Pandoc self-closing tags carry a space: `<w:b />` ≠ `<w:b/>`
pandoc outputs `<w:b />` (space before the slash); your own injections write `<w:b/>`. Verification regexes must be `<w:b\s*/>`, otherwise they count only your own injections and none of pandoc's (one case: body bolding all correct, verification reported 0).

### 4.4 Display-equation tab-stop layout requires stripping `oMathPara`
The Word idiom "equation centered + number flush right" is paragraph tab stops (center 4153 / right 8306) + `[tab]equation[tab](n)`, but pandoc wraps display equations in an `<m:oMathPara>` display block that conflicts with runs on the same line. The reference manuscript's equation paragraphs are bare `<m:oMath>` + text runs. Countermeasure: strip the wrapper (together with `oMathParaPr`) and extract the number from the tail of the OMML generated by `\qquad\text{(n)}` (the run with `m:nor` + `m:sty="p"`) into a text run.

### 4.5 `|=` on an outer set inside a Python closure raises UnboundLocalError
Inside a nested function, `seen |= nums` is an assignment to the name `seen` → it becomes local for the whole function and the first read errors out. Use `seen.update(nums)` (a method call, not an assignment).

### 4.6 Verification must include XML well-formedness + pandoc read-back
Feature counts alone (counts, centering, font tags) missed 4.1's control-character pollution. The standard pair: `xml.dom.minidom.parseString()` on document.xml/styles.xml + read-back via `pandoc -t plain`. With both gates in place, problems are caught before shipping.

### 4.7 md caption lines with bold prefixes don't match `^(Figure|Table)`
Source md whose captions already carry bold prefixes (`**Figure 2** …`) get missed by skip rules written against line-initial `^Figure`; use a pattern that tolerates emphasis prefixes like `^\*{0,3}\s*(Figure|Table)\b`, otherwise the body-bolding pass wraps the caption in another layer of `****`.

### 4.8 The verification gate must derive its expectations from the md being built (2026-12-05)

The gate once hard-coded one manuscript's snapshot (17 captions, 20 display equations, 17 numbered) and called `sys.exit(1)` **before** `os.replace`, so every other manuscript was refused with no output and two temp files (`_tmp_build.md`, `_tmp_ref.docx`) left in the repo. Now: expected captions = bold-start caption lines + `Table/表 N.` lines; expected display equations = `$$` count ÷ 2; expected numbers = `\tag{` count; plus a "clean equation paragraph" check (no body text beside the equation/number). Temp files are removed on failure too; `_tmp_out.docx` is kept for inspection.

### 4.9 Chinese caption labels span several runs

pandoc splits `表 S1. 三套网格…` into runs `表` | ` S1. ` | `三套网格…` (eastAsia-hint run vs Latin run). A label regex applied to the first `<w:t>` alone never matches, so `bold_caption_label` silently did nothing for 中文稿. Fix: concatenate the run texts, locate the label on the concatenation, split the run where the label ends (` S1.` bold, trailing space plain).

### 4.10 Language detection must ignore image paths

An English manuscript whose figures carry Chinese filenames (`./figures/两种网格的示意图.png`) was detected as Chinese: `lang=zh-CN` and a「参考文献」heading inside an English paper. Detect CJK on prose with `![…](…)` removed. For Chinese builds the eastAsia font is SimSun (TNR for English builds), and `Heading4` gets a real style (10.5 pt bold italic) because the reference manuscript never had a fourth level.

### 4.11 `\b` never matches before a CJK character; `S1` and `1` are different figures

`如图 5` has no word boundary before 图 (CJK characters are `\w` in Python `re`), so `\b(Figure|图…)` misses every `如图 N`; use `(?<![A-Za-z])`. And `Figs. S1` must not consume the first occurrence of `Fig. 1`: key the seen-set by `S`/`N` + number. Also skip lines that *start* with `Fig. N` in `bold_first_fig_refs`, otherwise the body sentence `Fig. 4(a) shows…` becomes a line-start `**Fig. 4**(a)` and is then counted as a caption.

### 4.12 `<w:t[^>]*>` is not a text-element pattern

`[^>]*` also eats `abs>` / `ab w:val="center" …/`, so `<w:t[^>]*>` matches `<w:tabs>` and `<w:tab w:val="center"/>` — every equation paragraph then looked like it "carried body text". Match text elements strictly: `<w:t(?: [^>]*)?>`.

### 4.13 Never rebuild a span between runs: inline OMML lives *between* `<w:r>` elements ⚠️ (2026-12-06)

To bold a caption label that spans several runs, the first version of `bold_caption_label` collected every `<w:r>…</w:r>` of the paragraph and returned `q[:first.start()] + rebuilt_runs + q[last.end():]`. Inline math (`<m:oMath>`) sits between runs, not inside them, so every `$…$` in every caption silently vanished (15 captions, 98 formulas in one manuscript) while the gate stayed green — the only math check compared `<m:r>` counts *inside* captions against themselves (0 == 0). Fix: rebuild only the runs that make up the label and splice `q[last_label_run.end():]` back untouched. Gate: inline `$…$` counted on the md caption lines must equal `<m:oMath>` counted in the docx caption paragraphs. Lesson: any post-pass that re-serialises a paragraph must be diffed for *element counts* (oMath, drawing, hyperlink) against the md, not just for the features it touches.

### 4.14 Verify the deliverable visually, and in a second renderer

The dropped caption math was invisible to every structural check and only showed up when the PDF was rasterised and looked at. Word COM export is the authoritative renderer; LibreOffice headless (`soffice --headless --convert-to pdf`) is a 20-second fallback that also exposes width problems (an equation wider than the text block pushes the right-tab number onto the next line — check the widest momentum equation of the manuscript first).

### 4.15 Word COM `ExportAsFixedFormat` can hang while the UI export works (2026-12-06)

On one machine Word's PDF export through COM (`$doc.ExportAsFixedFormat(path, 17)`) hung indefinitely — even for a blank "hello" document, in safe mode (`/a`, zero add-ins), with the default printer switched, and after a reboot — while 文件 → 导出 → 创建 PDF in the Word UI exported the same files in seconds. So "COM export hangs" is not evidence that Word is broken; do not spend the user's time on repairs for it. For a visual check of generated docx use LibreOffice headless (`soffice --headless --convert-to pdf --outdir … file.docx`, ~20–40 s for a 17 MB manuscript) and rasterise with PyMuPDF; equation glyphs differ from Word, but sizes, overlaps, table rules and caption behaviour are all visible. Kill hidden `WINWORD` instances a hung COM call leaves behind (`MainWindowHandle -eq 0`).

### 4.16 Table look is a user ruling, not a reference-manuscript fact

The reference manuscript had no tables; the first "full grid, 10.5 pt, double-spaced" rule was this project's own guess and the user rejected it as ugly (2026-12-06). Current rule: horizontal rules only, all cell content including OMML runs at 9 pt, single spacing, caption `keepNext`. Apply the size to `<m:r>` runs explicitly (OMML does not inherit cell sizes reliably) and keep the schema order `<w:rPr>` before `<m:rPr>`.

### 4.17 pandoc's `\square` is U+25AB, a *small* square (2026-12-06)

`\overset{\square}{\tau}` becomes `m:limUpp` whose limit run holds U+25AB ▫ — in Cambria Math that glyph is deliberately tiny and the user found it too small in Word. Fix in the pipeline (`square_accent_sub`): swap ▫ → □ (U+25A1) and give the run `<w:rPr><w:sz w:val="28"/></w:rPr>` (14 pt; `w:rPr` must precede `m:rPr`). LibreOffice ignores the size on import, so verify this one in Word, not in the fallback renderer.

### 4.18 Same-page rules are three Word switches, not luck

Figure + caption on one page = `keepNext` on the *image* paragraph; table + caption = `keepNext` on the caption paragraph (and `keepLines` on every caption); a table that must not split = `cantSplit` on every row plus `keepNext` on every paragraph of every row but the last. Insert each right after `<w:pStyle/>`/`<w:trPr>` to respect the schema order, and gate them (`figures keep with caption`, `captions keep lines`, `tables unsplittable`). Column widths, by contrast, are an md matter: for wide pipe tables pandoc takes relative widths from the separator-line dash counts, so a wrapping column is fixed by lengthening its separator cell (e.g. `|:-----------|------:|…`), not in the docx.

### 4.19 A landscape full-page figure: rotate the media, not the drawing (2026-12-06)

The wide contour array (`云图阵列_eps05.png`, 2746 × 5224 px) is a landscape figure saved rotated clockwise, and it had to sit alone on a landscape A4 page with its caption below. Doing the rotation with DrawingML (`<a:xfrm rot="16200000">` + swapped `wp:extent`) is what Word itself writes, but LibreOffice rendered the picture not at all (blank page, caption alone on the next page) — and Word could not be used to check (COM export hangs, §4.15). Robust alternative: rotate the PNG itself with Pillow at build time (`Image.ROTATE_90`, save with the same DPI) and write it back into the zip entry; then the docx holds an ordinary landscape picture. The page is made landscape with OOXML sections: a 1 pt **empty** paragraph before the image carries the portrait `sectPr` (ends the portrait section), a 1 pt empty paragraph after the caption carries the landscape `sectPr` (ends the landscape section), and the body-level `sectPr` keeps the following text portrait. One landscape page results, containing exactly [image, caption]. Do not attach either `sectPr` to a real text paragraph: Word then treats that paragraph's last line as a non-final line and stretches it across the full width (justified "末行被拉满") — the user caught it on both the paragraph before the figure and on the caption.

### 4.20 Double line spacing doubles an image line

With `line=480` (double) on an image paragraph, the line height becomes twice the picture height — a 22 cm picture reserves 44 cm and its caption is pushed to the next page even on a landscape page. Image paragraphs get `<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>`. More generally: when a figure and its caption refuse to share a page despite `keepNext`, check the image paragraph's spacing before suspecting the breaks. Also: pandoc copies media as `media/rIdNN.png`, so match landscape figures by the `pic:cNvPr descr` path, never by the media filename.

### 4.21 Fitting table columns: two traps in pandoc's table XML (2026-12-06)

pandoc emits `<w:tblW w:type="pct" w:w="5000"/>`, `<w:tblLayout w:type="fixed"/>`, one `<w:gridCol w:w="N"/>` per column (equal, or from the md dash counts) and **no `tcW` in the cells, some of which carry a self-closing `<w:tcPr />`**. Writing a `tcW` by testing only for `<w:tcPr>` duplicates the element (`<w:tcPr>…</w:tcPr><w:tcPr />`); match `<w:tcPr ?/>` explicitly. And when normalising column widths to the text width, never dump the rounding remainder onto the last column — with nine columns the clamped minimums overshoot and the last column went to −320 twips; clamp to a floor, then take or give the remainder on the widest column in a loop. Width model that worked: hard = longest unbreakable token (data never wraps), want = min(content, 3.2 cm); spare room split equally across columns (so widths converge), overflow shrinks only the soft part.

## 5. Deliverables (shipped in this skill)

| File | Description |
|---|---|
| `references/word-format-spec.md` | The extracted format specification (full tables: page/typography/headings/captions/equations/tables) |
| `scripts/_rebuild_word.py` | Full md→docx pipeline: `\tag` preprocessing, style injection, post-processing, verify-before-write |
| `scripts/_fix_docx_format.py` | In-place patches on hand-edited docx: TNR, image centering, table gridlines |
