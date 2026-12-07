# Engineering Learnings & Design Notes

Notes from building `slides-translate` to convert English ML lecture PDFs (960×540 pt) into editable German `.pptx` and Apple Keynote (`.key`) decks while preserving formulas, figures, tables, and layout.

---

## 1. PDF Font & CID Decoding (`cid_maps.py`, `extract_pdf.py`)

- **Why `PDFPageAggregator.render_char()` instead of `extract_pages()`**:
  - Subsetted math fonts (notably `CambriaMath`) in lecture PDFs often lack a usable `cmap` table, have doubled `ToUnicode` strings (e.g., `'𝑥𝑥'`), or expose `LTChar.cid == 0` through `pdfminer`'s high-level `extract_pages()`.
  - Subclassing `PDFPageAggregator` (`_CharCollector.render_char`) provides the raw `(font, cid)` pair and transformation `matrix = (a, b, c, d, e, f)`, allowing exact `base_y = page_height - matrix[5]`, rotation `atan2(b, a)`, and effective font size `hypot(a, b)` extraction.
- **Explicit `(font_base, cid)` override table (`CID_OVERRIDES`)**:
  - Verified overrides map missing/broken glyphs across `CambriaMath`, `Wingdings-Regular`, `SegoeUISymbol`, `ArialMT`, and `SymbolMT`, while `ITALIC_MATH_CIDS` restores italic styling on math variables and Greek symbols.
  - Private Use Area arrows (`\uf0e0`, `\uf0df`, `\uf0e8`) are normalized to `→` / `←` in `decode_char()`.
- **Simulated-bold deduplication (`_dedup_cambria`)**:
  - PDF exporters sometimes draw `CambriaMath` glyphs twice with a sub-point offset to simulate bold. Filtering duplicate `CambriaMath` characters within `0.7 pt` in `x0` and `base_y` eliminates doubled math symbols without dropping legitimate repeated characters.
- **Combining vector accents (`_merge_vector_accents`)**:
  - Vector arrows (`U+20D7`) are emitted in PDFs as separate positioned glyphs above the base character. Merging them into `[[VEC:<char>]]` preserves them intact through translation and lets `build_pptx.py` reconstruct them as inline OMML `<m:acc m:val="⃗">` objects.

---

## 2. Native Math via OOXML `<a14:m><m:oMath>` (`omml.py`, `build_pptx.py`)

- **Keynote & PowerPoint native math preservation**:
  - Wrapping `<m:oMathPara><m:oMath>...</m:oMath></m:oMathPara>` inside `<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math">` inside a slide textbox paragraph produces editable native equations in both PowerPoint and Keynote 14.2.
- **Equation font sizing quirk**:
  - Setting `<a:rPr sz="..."/>` directly inside `<m:r>` is ignored or overridden by Keynote. Instead, `_add_formula_box()` sets `<a:defRPr sz="...">` with `<a:latin typeface="Cambria Math"/>` on the containing `<a:pPr>`.
- **Curated `DISPLAY_FORMULAS` registry**:
  - Complex display formulas (multi-line fractions, summations, square roots, limits) are defined per `(deck_key, page_num)` with verified PDF-pt bounding boxes in `DISPLAY_FORMULAS`.
  - Each formula bbox masks the corresponding region from both free text extraction and rendered background graphics. Widening formula bboxes when trailing/stacked tokens leak (e.g., exponents or summation limits) keeps stray characters out of adjacent text boxes.

---

## 3. Hybrid Table Extraction & German Fit (`extract_pdf.py`, `build_pptx.py`)

- **Whitelisting real table pages (`KNOWN_TABLE_PAGES`)**:
  - `pdfplumber.find_tables()` frequently misclassifies bordered diagrams and flowcharts as tables. Restricting table extraction to audited page sets in `KNOWN_TABLE_PAGES` eliminates false-positive tables.
- **Splitting newline-merged subrows (`_extract_tables`)**:
  - Some 2-row PDF tables pack multiple logical rows as stacked lines inside a single cell (e.g., `02.Data` pages 60–61). `_extract_tables` detects these stacked lines by `base_y` and splits them into separate native PowerPoint rows while preserving per-subrow fill colors via `_find_cell_fill()`.
- **Per-row font fitting (`_fit_table_row_font_sizes`)**:
  - German headers and cell labels are often wider than English originals. Computing a uniform font size per row from column widths, longest word token (`avail_w / (longest_tok * 0.62)`), and single-line row height (`max(6.5, (rh - 1.5) * 0.70)`), alongside tight left/right cell padding (`0.5 pt` for narrow `<42 pt` columns, `1.5 pt` otherwise), prevents mid-word header wrapping and vertical overflow.

---

## 4. Text-Stripped Graphics & Disjoint Component Splitting (`extract_pdf.py`)

- **Why text-stripped rendering**:
  - Rendering figures with `pypdfium2` after removing text objects yields crisp, transparent (`fill_color=(0, 0, 0, 0)`) vector/raster backgrounds so translated text can sit cleanly on top as editable PowerPoint/Keynote shapes.
- **Form XObject quirk (`_strip_text_objects_from_container`)**:
  - `FPDFPage_RemoveObject` works on top-level page objects, whereas direct object removal inside `FPDF_PAGEOBJ_FORM` containers is not uniformly exposed across `pdfium` builds. For form objects, setting both fill and stroke color alpha to `(0, 0, 0, 0)` cleanly hides baked-in text.
- **Selective text retention (`KEEP_GRAPHIC_TEXT_BOXES`)**:
  - Axis ticks, scatter point coordinates, and dense chart annotations that belong inside the figure rather than editable slide text are whitelisted in `KEEP_GRAPHIC_TEXT_BOXES` so they remain in the rendered PNG and are excluded from `text_boxes`.
- **Disjoint component splitting (`_render_graphics_layer`)**:
  - Rendering an entire slide minus text into one full-slide PNG causes a right-side figure to pull the image box leftward over body text. Downsampling the alpha channel to a 12 px coarse grid (`~4 pt` at `scale=3.0`), dilating by 2 cells (`~8 pt`) so nearby chart elements stay grouped, and running BFS extracts independent bounding boxes for each figure.
- **Footer cutoff (`top >= 508`)**:
  - Filtering running footers at `top >= 508.0` removes slide footers from both text and rendered graphics without clipping low-placed equations or source URLs (`y ≈ 490–502`).

---

## 5. Line Grouping, Rotated Labels & German Layout (`extract_pdf.py`, `build_pptx.py`)

- **Segment-based horizontal grouping (`_group_horizontal_lines`)**:
  - Grouping characters from largest font size down, with horizontal proximity checks (`h_pad = 15.0` for small sub/superscripts, `max(22.0, max_sz * 1.45)` for normal runs) and subsequent same-baseline segment merging (`<= max(20.0, max_sz * 1.35)` or `32.0 pt` after bullets), keeps sub/superscripts attached to their terms while preventing distant columns on the same baseline from merging.
- **Cluster boundaries & short stacked labels (`_extract_textboxes`)**:
  - Never clustering across an intervening `DisplayFormula` bbox prevents paragraphs above and below centered equations from merging.
  - Joining wrapped continuation lines only when the previous line width exceeds `160.0 pt` prevents short stacked diagram labels from collapsing into one paragraph.
- **90°-rotated labels (`rot90` & `_compute_textbox_rect`)**:
  - Rotated vertical labels (such as KDD stage columns) lose spaces if characters are joined naively; preserving explicit space glyphs and inserting spaces on `base_y` gaps (`step > sz_line * 0.95`) recovers clean words, and adjacent vertical lines within `26.0 pt` merge into multi-paragraph rotated boxes.
  - PowerPoint swaps visual width and height after `±90°` rotation. Bottom-anchored `-90°` multi-paragraph boxes must expand upward toward `top_limit` (below the title/preceding boxes) rather than symmetrically downward into the footer.
- **Obstacle-aware sizing & gentle shrink (`_compute_textbox_rect`, `_estimate_fit_scale`)**:
  - Textboxes expand toward `right_limit` / `left_limit` bounded by neighboring textboxes, tables, formulas, and non-enclosing graphics; short labels (`raw_w < 150 pt`) expand symmetrically around their center to stay aligned over diagrams.
  - When German text wraps taller above an obstacle (`formula`, `table`, `graphic`, or lower textbox), `_estimate_fit_scale` steps the font scale down (`0.95`, `0.90`, `0.85`, `0.80`, floor `9.0 pt`) to avoid overlap.

---

## 6. LLM Translation & Markup Round-Tripping (`translate.py`)

- **Inline markup serialization**:
  - `paragraph_to_markup()` encodes bold, italic, subscript, superscript, color hex, and hyperlink index (`[[B]]`, `[[I]]`, `[[SUB]]`, `[[SUP]]`, `[[C:HEX]]`, `[[A:IDX]]`) while keeping leading/trailing whitespace outside the tags. This lets the LLM reorder words naturally in German while `markup_to_runs()` restores exact run attributes and normalizes `→` spacing.
- **Batching, caching & skip rules**:
  - Deduplicating identical source strings across a deck and caching translations on disk (`build/{deck}_translations.json`) makes layout/geometry iteration fast and ensures consistent terminology.
  - Pure math expressions, URLs, numbers, and author names are skipped via `_should_skip_translation()`.
  - Calls `pi -p` with `--no-tools --no-session --no-context-files --no-extensions --no-skills --thinking off` (35 strings per batch, primary `xai/grok-4.7`, fallback `zai/glm-5.4`).

---

## 7. Keynote 14.2 Automation & Programmatic QA (`keynote_export.py`)

- **Why `.pptx` first**:
  - Keynote fails to import PDFs directly via AppleScript (`ERROR -1700`), so building `.pptx` first and opening it in Keynote 14.2 (`open` → `save ... in .key` → `export ... as PDF`) is the reliable path to native `.key` files.
- **Programmatic QA (`audit_qa_pdf` in `keynote_export.py`)**:
  - Exporting a QA PDF from Keynote and inspecting it via `pdfplumber` checks every slide for stray `[[`/`]]` tags, Unicode replacement glyphs (`\ufffd`), edge/footer overflows (`x1 > 935` or `bottom > 508`), empty/short pages, overlapping body words (`len > 2`), and (when given the source `.pptx`) card text overflows, picture/table boundary overflows, and text-over-image collisions (`check_pic_hits=True`; pass `check_pic_hits=False` for translated decks with overlaid figure labels).
  - `render_qa_grids()` calls `pdftoppm -png -r 120` and builds 3×3 PNG contact sheets for final visual review.
- **Reusable authoring & regex bracket pitfall (`deck_helpers.py`, `omml.py`)**:
  - Generalizing `m_vec` into `m_acc(body, chr_val)` + `m_hat(body)` lets authored decks emit native Keynote/PowerPoint hat accents (`ŷ`, `b̂`) inside `<a14:m><m:oMath>`.
  - When parsing inline markup like `[[C:INDEX['car']=663]]` or `[[C:z = [0,6; 1,1]]]`, a naive `[^\]]+` character class cuts off at the first `]` inside code spans and leaks stray `]]`. Matching with `r"\[\[(R|B|K|C|I|SUB|SUP|VEC):((?:(?!\[\[).)*?)\]\](?!\])"` keeps inner/trailing single `]` characters intact.

---

## 8. Agent Session & Visual QA Context Discipline

When running AI-assisted slide QA loops over multi-page decks:
- **Prefer programmatic `pdfplumber` checks over reading PNGs**: Full-page slide renders (base64 PNGs) quickly bloat session payloads (e.g., 144 images ≈ 69 MB) and can push token estimators past per-turn compaction limits, breaking auto-compaction.
- **Keep strict image budgets**: Only inspect page images when a visual check is strictly necessary (≤4 images per turn, ≤8 per session) and record findings as concise text (`page`, `issue`, `fix`).
- **One thread per document & manual early compaction**: Keep each large deck in its own session and compact manually before payloads grow too large (~<1.8 MB) rather than relying on late auto-compaction.
- **Avoid mid-round model/thinking switches**: Changing model or thinking settings mid-tool-round can trigger HTTP 409 conflicts.

