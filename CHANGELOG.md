# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/); versions follow
semver, with the pre-1.0 convention that **breaking changes bump the minor**.

## [Unreleased]

### Security

- Added a `SECURITY.md` security policy: the latest published 0.9.x release
  is supported, vulnerabilities go through GitHub's private vulnerability
  reporting, and reports should be reproduced against this library (#203).

- The minimum `@xmldom/xmldom` version is now `^0.9.12` (was `^0.9.10`).
  0.9.11 and 0.9.12 fix a series of advisories in the XML parser and
  serializer: quadratic memory on deeply namespaced documents, quadratic
  attribute de-duplication, ReDoS on an unterminated processing instruction,
  and several `requireWellFormed` serializer bypasses. This library uses
  neither `requireWellFormed` nor entity references, and upstream states the
  serialized output of well-formed input is byte-identical. The SAX regex
  cache in `xmldom-sax-patch.ts` still applies on 0.9.12 (the per-closing-tag
  `g.reg(...)` call is unchanged upstream). Raising the minimum is what
  propagates the fix to installs of this package.
- The `image-size` resolution in `package.json` is raised to `^2.0.4`
  (fixes two high advisories, patched in 2.0.3). This library does not call
  `image-size` itself since 0.9.1 (`src/helper/image-dimensions.ts`); it is
  pulled in by `pptxgenjs`, whose own range is `^1.0.0`. A Yarn `resolutions`
  field only affects this repository's own install and is not published, so
  downstream installs still get whatever their package manager resolves for
  `pptxgenjs`'s range. Override it in your own project if you need the
  patched version.

### Added

- `slide.useSlideLayout()` accepts a selector object
  `{ layout, master?, template? }` to pick a layout of the output
  presentation by name, including the root template's own layouts (#136):
  `{ layout: 'Nur Titel', template: 'root' }` or
  `{ master: 'Orange Design', layout: 'Titel und Inhalt' }`. `master` is the
  name PowerPoint shows for the master (its theme name, or the master's own
  name if set); `template` is `'root'` or the alias of the template a
  layout was imported from. The selector is resolved at write time and
  never imports a master. No or more than one match rejects `write()` with
  the new `SlideLayoutNotFoundError`, which lists the available or
  ambiguous layouts (a warning with `continueOnError`). New exports:
  `SlideLayoutSelector`, `SlideLayoutInfo`, `SlideLayoutNotFoundError`.

- `pres.modifyMaster(n, callback)` and `pres.modifyLayout(n, callback)`
  modify a slide master or layout that is already part of the root
  template in place (#85), with the `modifyElement` / `addElement` /
  `removeElement` vocabulary of `addMaster`. No copy is made, the part
  keeps its number and every slide using it keeps using it. `n` is the
  1-based number of the part in the root template as loaded. Applied on
  `write()` before the slides, in call order with `addMaster`.
- `pres.removeMaster(n)` removes a slide master of the root template with
  its layouts, its theme (if no other part refers to it), their
  relationships and their `presentation.xml` / `[Content_Types].xml`
  entries (#85). Applied on `write()` after the slides; a master whose
  layout a slide still uses rejects `write()` with the slide and layout
  named. The removal steps follow the manual recipe worked out by
  @jhaase1 in the #85 discussion.
- `ILayout` gained `modifyElement`, `addElement`, `removeElement` and
  `modifyRelations`.

### Changed

- CI hardening (#204): both GitHub Actions workflows declare least-privilege
  `permissions:` for `GITHUB_TOKEN` (`contents: read` at the top level, the
  Pages write scopes only on the docs deploy job), every action is pinned to
  a full commit SHA with a version comment, and Dependabot keeps those pins
  current in one monthly grouped PR.

- `slide.useSlideLayout('<name>')` falls back to the root template's own
  layouts when the name is not found among the imported ones (#136).
  Previously such a call logged an error and kept the source slide's layout.
  A name that matches nothing anywhere still behaves as before.

- Internal: relationship handling now has a single implementation in
  `XmlRelationshipHelper` (#55). `parseRelationTarget`,
  `targetMatchesRelationship`, `getRelationshipItems`,
  `getRelationshipTargetsByPrefix`, `getTargetsByRelationshipType`,
  `getNextRelId`, `getMaxId` and `createRelationshipChild` moved there with
  their `XmlHelper` names; `XmlHelper.getTargetByRelId` became
  `XmlRelationshipHelper.resolveElementTarget`. All internal callers use
  the new home. The `XmlHelper.*` names remain as `@deprecated` delegates
  with unchanged signatures and will be removed in 1.0. The merged parser
  keeps both former behaviors: the `../diagrams/data` → `diagramData`
  subtype mapping and the absolute `/ppt/...` target matching (pptxgenjs
  output) now also apply to the instance methods
  (`getTargetsByPrefix`), and targets returned by the former `XmlHelper`
  statics carry the full `Target` shape (`filenameExt`, `updateTargetIndex`,
  …).

### Fixed

- `normalizeSlideMasterIds` resolves each `p:sldMasterId` entry to its
  master part through the relationship instead of assuming
  `slideMaster<i+1>.xml`, and raises a first id below 2147483648 to that
  minimum (PowerPoint's repair prompt otherwise, see #85).
- `archive.remove()` also drops the part's buffered DOM; previously a
  removed part that had been read as XML was written back on output.

- Copying a chart now also copies the `_rels` file of its `chartUserShapes`
  drawing (#215). Previously only the drawing's XML part was copied; if the
  drawing itself had relationships — e.g. a picture embedded in a chart
  annotation, as produced by think-cell — the copy's `r:embed` pointed at
  nothing in the output archive. PowerPoint reports this as "The picture
  can't be displayed" when the affected slide is opened, even though a
  cached slide-panel thumbnail can still render correctly. Images referenced
  from the drawing's rels are copied and renamed the same way
  `relTypeChartImage` images on the chart itself already were; cloning the
  same chart several times gives each copy its own drawing rels and image.
  Other internal relationship types in such a drawing are copied unchanged
  with a warning. New `PptPaths.drawing()`, `PptPaths.drawingRels()`,
  `PptPaths.relsOf()` and `PptPaths.relative.drawing()`.
- `cleanup: true` no longer removes images that are referenced only by a
  copied chart (e.g. scatter point markers) or by its user shapes drawing.
  The `ContentTracker` now collects image relations of `ppt/charts` and
  `ppt/drawings` parts in addition to slides, masters and layouts.
- `setChartData` fills a chart cache that holds no point at all. A chart
  saved with empty `c:numCache`/`c:strCache` caches (PowerPoint writes such
  "legend-only" charts, and a template may ship a stripped cache) could
  never receive a `<c:pt>`: a missing point is cloned from its last sibling,
  and with no sibling the element factory did not know the tag. Every point
  logged `Could not assert required tag: c:pt@index:…`, the embedded
  workbook was written correctly, and PowerPoint — which renders from the
  cache — showed an empty series until "Edit Data" was opened. The first
  point is now created inside the cache (`c:numCache`, `c:strCache`,
  `c15:dlblRangeCache`, `c:numLit`, `c:strLit`), after `c:formatCode` and
  `c:ptCount`; later points clone it as before. The same applies to `cx:pt`
  in a chartex `cx:lvl`. **Behavior change for consumers relying on the old
  outcome**: a legend-only chart no longer stays empty; it shows the values
  that were passed to `setChartData`. A wrapper with no cache at all (a
  `c:numRef` holding only `c:f`) still logs the warning; the warning's
  wording and level are unchanged.
- XML parts that start with a UTF-8 byte order mark (written by some
  .NET based tools such as Aspose.Slides, and in some of PowerPoint's
  built-in themes) are parsed in every archive mode. xmldom rejected them
  (`processing instruction at position 1 is an xml declaration which is
  only at the start of the document`) unless `archiveType.decodeText`
  was set, which only exists for the `jszip` mode (#164).
  `Archive.parseXml()` now drops a leading BOM.
- A SmartArt diagram without a drawing part can be copied. The drawing
  part (`ppt/diagrams/drawing<n>.xml`) is a cached rendering written by
  PowerPoint 2010 and later; diagrams from older versions or other tools
  do not have it, and copying them failed with `Could not find file
  ppt/diagrams/drawing<n>.xml`. The drawing is now copied — along with
  its relationship and content type — only if the source has one.
- A slide with a picture or an OLE object that is linked to a file
  outside of the presentation (relationship with `TargetMode="External"`,
  e.g. `file:///C:/logo.png`) can be copied. `Image.getAllOnSlide()` and
  `OLEObject.getAllOnSlide()` returned linked targets as well, and copying
  them failed with `Could not find file ppt/media/file:///…`. Linked
  targets are skipped now; their relationships are copied with the slide
  unchanged.
- Charts, images, diagrams and OLE objects copied into a root template
  no longer overwrite parts of the root template that are still in use.
  New parts are numbered after a counter that started at the *number* of
  existing parts (`image*` files, chart and diagram content types), while
  automizer itself names media `media<n>` and the numbering of a root
  template can have gaps — e.g. an output of automizer loaded as root
  again. A new image, chart (with its workbook, style, colors, theme
  override, …) or SmartArt could then be written to a name that is taken,
  and another slide showed the new content. Numbering now continues above
  the highest number in use; the counts reported by `write()` are
  unchanged. OLE embeddings were named after the slide-local relationship
  id (`oleObjectrId3-created.bin`), so the objects of two slides could
  collapse into one file; they are now named `oleObject<n>` from the
  `oleObjects` counter.
- The same holds for slides, notes slides, slide masters, slide layouts
  and themes: their numbering continues above the highest number in use,
  too. In a root template written with `removeExistingSlides` (its slides
  start above 1) or with `removeMaster()` (gaps in masters and layouts),
  the first slide, master or layout that was added replaced an existing
  part. The slide list then referred to one slide part twice and
  `[Content_Types].xml` held duplicate entries, which the Open XML SDK
  refuses to open. A number freed by `removeMaster()` is not handed out
  again either. The counts reported by `write()` are unchanged.
- A picture whose media file is not named `image<n>` can be modified,
  added with `addElement` and removed. `resolveElementTarget()` only
  accepted image relationships with a target starting with
  `../media/image`, but automizer names the media it copies `media<n>`
  itself — so on a slide of an automizer output used as template, these
  calls failed with `Cannot read properties of undefined (reading
  'file')`. Pictures are now resolved by their relationship type, like
  `Image.getAllOnSlide()` already did.
- A slide with an embedded Excel workbook (Insert > Object) can be
  copied. The workbook is related by a `package` relationship, and
  `XmlRelationshipHelper.targetMatchesRelationship()` let every `package`
  relationship match any prefix — meant for the workbook of a chart, it
  made the slide's workbook pass for a chart (`Could not find file
  ppt/charts/chart0.xml`), a SmartArt diagram, or the slide layout, whose
  relationship target was then rewritten. A `package` relationship now
  matches an `../embeddings/` prefix only.
- The embedded workbook itself is copied along with the slide.
  `OLEObject.getAllOnSlide()` only returned `oleObject` relationships, so
  an Office document related as a `package` (Excel sheet, Word document,
  …) was left behind and the copied slide referred to a part that is not
  in the output. It is now copied to `ppt/embeddings/oleObject<n>.<ext>`
  like other embedded objects, keeps the `package` relationship type and
  gets its content type; `.xlsm`, `.xlsb`, `.docm` and `.pptm` keep their
  extension as well.
- Picture bullets are no longer removed from imported slides, layouts and
  masters (#231). `a:buBlip` had been on the list of unsupported tags since
  0.8.0: every paragraph with a picture bullet lost the bullet, and, where
  the bullet was its only paragraph property child, its margin, indent and
  level as well. The bullet image is copied with its slide, layout or master
  like any other image.
- `addElement()` copies the images of a shape that has exactly one
  hyperlink (a picture fill, picture bullets), and the hyperlink of a
  picture that is a link. Both were imported by a shape class that only
  handled one of the two relationships, so the added element referred to a
  relationship id that does not exist on the target slide.
- `assertRelatedContents` works again (#232). Since 0.3.2 the option was
  not read: `Slide` and `Master` passed `showIntegrityInfo` for both
  arguments of the integrity check, so `assertRelatedContents: true` alone
  did nothing, and `showIntegrityInfo: true`, documented as logging only,
  logged nothing and copied missing related content instead.
  `assertRelatedContents: true` now copies related parts that were left
  behind in the source template, and `showIntegrityInfo: true` logs a
  warning for each of them. For compatibility, `showIntegrityInfo: true`
  alone still copies as well; set `assertRelatedContents: false` to only
  log. The implied copy will be removed in a future minor version.
- Copying missing related content no longer fails on, or damages, slides
  that are complete. With the copy switched on, a slide with an internal
  link to another slide or with an image from `loadMedia()` /
  `loadMediaBuffer()` rejected `write()` with `Could not find file …`,
  because the target is written later in the run; and the leftover
  relationship of a modified chart was "fixed" with a second copy of the
  chart part without its relationships, which PowerPoint offers to repair.
  Such targets are left alone now. A copied part is registered with the
  content type it has in the source template (it was `image/<extension>`
  for any extension unknown to the library) and is named
  `<name>-<random>.<ext>` instead of `<name>.<ext>-<random>.<ext>`. A part
  with related parts of its own is reported and not copied.

## [0.9.4] — 2026-09-28

Table fill fidelity, a `cleanup: true` crash on fallback-less SVG pictures,
and dangling chart content types. No API changes: `setTable` accepts the same
data as before and writes the same XML for values without a line break; the
row-fitting fix only affects tables that were filled with fewer columns than
the template has. See "Known issues" for the one `setTable` case that is
still open.

### Added

- `setTable` writes forced line breaks inside a cell. A `\n` in a cell value
  (or `\v`/U+000B, which PowerPoint hands out for Shift+Enter) used to land
  as a literal character in the cell's single `<a:t>`, so a head like
  "Stick (solid)" could not be split over two lines. Each line is now a
  clone of the cell's run, separated by an `<a:br/>` in the same paragraph;
  runs and breaks carry a copy of the cell's `<a:rPr>`, including the
  `TableRowStyle` of that cell. Consecutive breaks give an empty line with no
  run of its own, as in `setMultiText`. Soft breaks are now removed together
  with the surplus runs a cell value replaces, and a row-padding cell (see
  below) is cleared of them too, so a cell cloned from a broken neighbour
  does not inherit its breaks. Values without a break write the same XML as
  before.

### Fixed

- `setTable` no longer leaves table rows with more cells than the grid has
  columns. When the data was narrower than the template table,
  `ModifyTable.sliceCols()` trimmed `<a:tblGrid>` but every `<a:tr>` kept the
  template's surplus `<a:tc>`. PowerPoint ignores the extra cells, but
  LibreOffice draws such a table at the top edge of the slide instead of at
  its `<a:off>`. Rows are now fitted to the grid: surplus cells are removed, a
  `gridSpan` reaching past the new width is clamped, and a row shorter than
  the grid is padded with an empty clone of its last cell. Also,
  `ModifyTextHelper.content` now fills an `<a:t/>` that has no text node;
  before, the value was silently dropped. Cell values are unchanged: `null`
  and `''` clear a cell, and `undefined` keeps the template text.

- Copying a slide that contains an SVG picture written **without a raster
  fallback** no longer throws `TypeError: Cannot read properties of undefined
  (reading 'filename')` under `cleanup: true`. Such a picture is a bare
  `<a:blip>` with no `r:embed` — the only relationship lives on the
  `<asvg:svgBlip>` in its `extLst`. `ContentTracker` pushed a tracked target
  for the attribute-less element anyway; it resolved to no relationship and
  the `undefined` reached the collector. The tracker now skips elements that
  do not carry the tracked attribute, and `getRelatedContents()` drops
  unresolvable targets instead of passing them on (`collect()` and
  `addAndAnalyze()` both dereferenced them). The svg media is unaffected — it
  is tracked through the `asvg:svgBlip` relation tag with its real rId.

- Copying a chart no longer registers `[Content_Types].xml` overrides for
  style parts the chart does not have. `Chart.appendTypes()` unconditionally
  wrote an `Override` for `colors{n}.xml`, `style{n}.xml`,
  `themeOverride{n}.xml` and `drawings/drawing{n}.xml` (chart user shapes),
  while `copyChartStyleFiles()` only copies each of those when the source
  chart actually relates to it. Every chart without user shapes or a theme
  override therefore left dangling overrides behind — 233 of them across the
  test outputs, and OPC validators report one warning per orphan (PowerPoint
  itself ignores them). The overrides now follow the copied parts, and the
  `xlsx` default is only declared for charts that have a workbook. Package
  invariant 9 fails any output that registers a content type for a missing
  part.

### Known issues

- `setTable` with **more** data columns than the template table has: the
  cells added for the extra columns are cloned from the row's last cell
  *after* it was filled, so a per-cell `TableRowStyle` on that neighbour
  (colour, bold) carries over into the new column. Pre-existing, not new in
  this release; tracked in `ROADMAP.md` ("a table cell added for a new column
  inherits the styled neighbour's run style"). Size template tables to the
  largest column count you fill, or grow them with `expand` before filling.

## [0.9.3] — 2026-08-22

Completes the certified 0.9.2 release candidate: the certification sweep that
cleared 0.9.2 ran with both `fix/hyperlink-rel-type-guards` **and**
`fix/master-import-ole-and-image-rels` applied, but only the former was merged
before tagging. This release adds the missing branch; there are no other
changes.

### Fixed

- Copying a slide, layout, or master no longer leaves orphaned image
  relationships behind. `Image.modifyOnAddedSlide()` appended a fresh
  relationship for every image on the copied part and left the source-named
  relationship in the `.rels` file; whenever that orphan's Target did not
  exist in the output archive (same basename, different extension in root vs
  source), PowerPoint prompted to repair the file. The existing
  relationship's Target is now pointed at the copied media file in place —
  the rId stays stable, the element XML no longer needs rewriting, and no
  orphaned relationships remain.
- `autoImportSlideMasters` no longer fails with "Could not find file
  ppt/slides/slide<n>.xml" when an imported slideLayout or slideMaster
  carries an OLE object (e.g. think-cell data objects).
  `OLEObject.updateSlideXml()` built a hardcoded slide path from the target
  number, which is a layout/master number on that path; it now uses the
  target-type-aware slide file the Shape base class already derives. Covered
  by a regression test with a schema-faithful OLE fixture on a slideLayout.

## [0.9.2] — 2026-08-22

> **Deprecated on npm.** This release shipped without the image/OLE
> relationship fixes that were part of its certified release candidate (see
> 0.9.3 above). Use 0.9.3 instead.

### Fixed

- Modifying a template shape that already carries a hyperlink
  (`slide.modifyElement()` on a shape classified as `ElementType.Hyperlink`)
  could corrupt the output file: PowerPoint reported "found a problem with
  content" and offered to repair, silently dropping the shape.
  `Shape.modifySlideTree()` unconditionally rewrote the shape's
  `<a:hlinkClick r:id>` to a separately precomputed id *after*
  `editTargetHyperlinkRel()` had already verified the existing relationship
  was correct — leaving an `r:id` with no matching `<Relationship>` entry in
  the slide's `.rels`. The rewrite is removed from the modify path;
  `Hyperlink.modify()` owns its relationship via `editTargetHyperlinkRel()`.
  On the append path (`slide.addElement()`), the rewrite to the freshly
  reserved id stays — it is what protects a cloned shape from colliding with
  an unrelated relationship already declared under its source rId on the
  target slide — and `ModifyHyperlinkHelper.addHyperlink()` now creates the
  matching relationship explicitly: it checks whether an existing
  `<a:hlinkClick>`'s `r:id` resolves to a relationship *of hyperlink or
  slide Type* before skipping (the genuine pptxgenjs-authored case). If the
  id is unmatched it creates the relationship for it; if it resolves to a
  relationship of the wrong Type it allocates a fresh id instead of silently
  pointing the hyperlink at an unrelated part. Contributed in part by
  [#205](https://github.com/singerla/pptx-automizer/pull/205).
- Importing a shape whose `a:hlinkClick r:id` is stale — pointing at a
  *structural* relationship of the source slide (classically `rId1` =
  slideLayout, `rId2` = notesSlide) — corrupted the package:
  `HyperlinkProcessor.copyMultipleHyperlinks()` (the GenericShape append
  path for multi-hyperlink shapes, and the fallback for hyperlink shapes
  whose rel lookup fails) cloned whatever relationship sat at that id, Type
  and all, giving the target slide a second slideLayout/notesSlide
  relationship with a source-numbered target — an OPC singleton violation
  ("can only have one instance of relationship that targets part") observed
  in field-generated decks. Only relationships of hyperlink/slide Type are
  copied now, and the two hyperlink id spaces are kept apart: ids present on
  the unmutated source element are imports and resolve against the source
  slide's rels, while ids added by modification callbacks during `prepare()`
  (e.g. `modify.htmlToMultiText()` links on an added element) already have
  their relationships on the target slide's rels and are left untouched.
  Hyperlinks that resolve in neither id space are stripped from the imported
  element with a warning, since a dangling `r:id` is itself a repair
  trigger. Downstream, the pre-fix behavior surfaced either as the repair
  prompt or as **silent link loss** — link text rendered, hyperlink gone or
  pointing at an unrelated part — depending on what sat at the colliding id,
  which made this fix release-blocking for correctness rather than an edge
  hardening. A certification sweep over field-generated decks that previously
  failed to open under the Open XML SDK opens cleanly with these guards in
  place. The Tier-1 package invariants (checked for every
  archive written by the test suite) now also fail on duplicate
  slideLayout/notesSlide relationships and on any
  `a:hlinkClick`/`a:hlinkHover` resolving to a structural relationship.

## [0.9.1] — 2026-08-20

Documentation, performance and dependency-security housekeeping on top of
0.9.0, plus chart and text-rendering fixes. No API breaking changes; one
visible behavior change: `htmlToMultiText` output now carries the vertical
spacing the HTML implies, so decks regenerated from HTML render with the
paragraph gaps they previously lacked (see **Fixed**).

### Added

- Documentation site at <https://singerla.github.io/pptx-automizer> (ROADMAP
  Phases 6.2/6.3): the README's feature documentation, split into per-feature
  pages under `docs/`, published with a generated typedoc API reference and
  full-text search; the README is reduced to pitch, install and one example.
- `MultiTextParagraph.paragraph.lineSpacing`/`spaceBefore`/`spaceAfter` accept
  `{ percent }` in addition to points: rendered as `<a:spcPct>`, spacing that
  scales with the paragraph's line height instead of a fixed point value.
- `ModifyPresentationHelper`, `XmlSlideHelper`, `XmlRelationshipHelper` and the
  `FindElementSelector` type are exported from the package root. The README
  documented imports for them (`pptx-automizer/src/...`, `./helper/...`,
  `./types/types`) that no npm consumer could actually resolve — only `dist/`
  ships.
- Every fenced ```ts example in `README.md` and `AI-INSTRUCTOR.md` is compiled
  against the current source on every `yarn test`
  (`__tests__/docs-examples.test.ts`, ROADMAP Phase 6.1) — documented API drift
  now fails CI.
- `yarn docs:api` generates the typedoc API reference into `website/docs/api`
  (gitignored).
- The docs site ships AI renderings, generated at build time (ROADMAP 6.4):
  `llms.txt` (per-page index with one-line descriptions), `llms-full.txt`
  (the guide corpus in one file), and a Markdown twin of every HTML page —
  guides and API reference — served at the page's URL plus `.md`.
- `AI-INSTRUCTOR.md` (shipped in the npm package) is now **generated from the
  documentation corpus** (`yarn docs:ai`; hand-written parts: mental model,
  rules list, minimal example) and covers every feature page instead of a
  condensed cheat sheet. A test fails `yarn test` whenever the committed file
  drifts from the docs it is built from.

### Changed

- **Memory no longer grows with deck size** (ROADMAP performance track).
  Every appended slide, master and layout (plus its rels and notesSlide) is
  serialized back into the archive and its parsed DOM dropped from the
  buffer as the last step of its append — previously every part's xmldom
  document (~25× the XML source size) stayed live until `write()`, which on
  large decks meant GC thrash and eventually `FATAL ERROR: Reached heap
  limit`. Measured on a synthetic 600-shapes-per-slide deck: 60 slides
  566 MB → 54 MB heap; a 400-slide run under `--max-old-space-size=900`
  used to die at ~slide 365 and now finishes with 149 MB. Guarded by
  `__tests__/memory-bounded-large-deck.test.ts`. Two internal surfaces
  moved with this: `IArchive` gained `flushXml(file)`, and the archive
  `buffer` is a `Map<string, ArchivedFile>` (was an array with a linear
  scan per `readXml`/`writeXml` — O(n²) in part count). Writing XML for an
  already-buffered path now *replaces* the buffered document (last write
  wins); before, the first buffered DOM silently won.
- `@xmldom/xmldom`'s SAX parser compiles a fresh RegExp for every closing
  tag it parses (~19 % of total runtime on parse-heavy runs, upstream issue
  in 0.9.10). A guarded runtime patch memoizes the grammar's RegExp
  compilation — ~20 % end-to-end speedup on template-heavy workloads; a
  no-op if a future xmldom version blocks or fixes it.
- Registering an appended slide/master/layout with the presentation is no
  longer quadratic in deck size (ROADMAP performance track, fix 5).
  `ContentTypeRegistry` caches the max rId of `presentation.xml.rels` and
  the `p:sldIdLst`/`p:sldMasterIdLst` elements per parsed document instead
  of rescanning the growing parts on every append, and appends to
  `[Content_Types].xml` and rels parts address the container via
  `documentElement` instead of a live `getElementsByTagName` walk of the
  whole part. Appending 3200 empty slides: 4.3 s → 2.2 s, with per-slide
  time now flat instead of climbing.
- `XmlHelper.sliceCollection`/`modifyCollection` snapshot xmldom's live
  node lists before iterating. Besides removing superlinear re-walks of the
  document (visible as ever-slower `Cleaning unsupported tag` steps on
  large slides), this fixes the iteration semantics when a callback removes
  elements: placeholder normalization previously skipped the element
  following each removed one.

### Fixed

- `htmlToMultiText` packed every paragraph flush against the previous one: the
  browser's default vertical margins (`<p>`, headings, list edges) were lost,
  and a trailing `<br/>` inside a block — invisible in HTML — became a real
  empty line. The converter now emits one collapsed gap
  (`spaceBefore: { percent: 100 }`) at every block boundary — between block
  paragraphs, at list edges including two adjacent lists, never between items
  of the same list — and drops exactly one trailing `<br/>` per block (plus
  the collapsed whitespace around it); a deliberate `<br/><br/>` keeps its
  empty line. Decks regenerated from unchanged HTML will render with these
  gaps where they previously had none.
- Chart per-point styling (`setChartData` with `categories[].styles`) no
  longer fabricates default-styled `<c:dPt>` elements. Previously every
  styled-looking point — including pseudo-styles such as `{ marker: {} }` or a
  color without `type` — produced a data point carrying a default grey
  `<a:solidFill>` plus `<a:ln><a:noFill/>`, which on **line charts** erased
  the line segments (the chart rendered as floating labels). Now a style that
  yields no applicable modification produces no `<c:dPt>` at all, and a
  created `c:spPr` starts empty — points inherit the series formatting except
  for exactly what the caller asked for. The same applies to a series
  `style.color` on a template series without `<c:spPr>`. Per-point border
  styles on template-less points now materialize as a bare `<a:ln>` in schema
  position instead of silently relying on the fabricated default (per-point
  *marker* styling remains modify-if-present).
- A created `<c:dPt>` now pins `<c:invertIfNegative val="0"/>`. OOXML
  defaults the absent element to *true*, so PowerPoint inverted the fill of
  negative-value **bar** points — rendering them white with a border and
  silently overriding the very fill the point was styled for. The pre-0.9.0
  code never hit this because it cloned the template's existing data point
  (inheriting its `invertIfNegative`); the empty-shell creation lost the flag.
  LibreOffice ignores `invertIfNegative`, which is why the tier-3 golden
  decks could not catch it.
- Documentation only — examples that documented APIs which never existed:
  `replaceText` has no regex/whole-word/case options (its options are the
  `openingTag`/`closingTag` tag delimiters, default `{{`/`}}`);
  `ModifyShapeHelper.setSolidFill` takes no color argument (it sets theme color
  accent6); `ModifyCleanupHelper.clearTextColor` must be wrapped in a callback
  (passed bare, the relationship element lands in its `color` parameter);
  table `expand.mode` is `'column'`, not `'col'`; `dLblPos` takes the
  `LabelPosition` enum. Added a "Deferred execution" section to the README.
- Documentation only — two claims that 0.9.0 had made stale: callback
  exceptions are no longer "swallowed" (a throwing callback or unresolvable
  selector rejects `write()` with a typed error unless
  `continueOnError: true`), and concurrent Automizer instances in one process
  are supported (the global state was removed in 0.9.0, with a regression
  test). `AI-INSTRUCTOR.md` and `docs/concepts.md` said otherwise.
- fs mode: `compressFolder` returned before the output stream finished and
  swallowed write errors, so callers could clean up the work directory while
  the zip was still being written. It now awaits stream completion and
  rethrows failures. (#202)

### Security

For the full review record of the changes below — findings, threat-model
discussion and open questions — see
[`reviews/pr-202-security-deps.md`](./reviews/pr-202-security-deps.md).

- Removed the `extract-zip` dependency (unmaintained since 2020;
  CVE-2026-19693: arbitrary file write via crafted zip symlink entries, no
  patched release). fs mode extracts via an internal jszip-based
  `extractToFolder` that rejects absolute and zip-slip entry paths and skips
  symlink entries. Note: the whole archive is held in memory while
  extracting, unlike the streaming extractor it replaces. (#202)
- Removed the `image-size` dependency (repo archived upstream;
  CVE-2025-71329/71330: infinite-loop DoS in its ICNS/JXL/HEIF parsers, no
  patched release) in favor of an internal loop-safe parser for PNG, JPEG,
  GIF, BMP, WebP and SVG. TIFF and ICO dimensions are no longer detected;
  cover cropping (`setRelationTargetCover`) falls back to default dimensions
  for such media with a warning. `pptxgenjs` still pins a vulnerable
  `image-size` transitively; the yarn resolution to the newest release
  remains in place as mitigation. (#202)

## [0.9.0] — 2026-08-12

The architecture audit of `ROADMAP.md` (Phases 0–5). Consumers should read
**Breaking changes** before upgrading: the `modify.*` call signatures are
unchanged, but the *types* behind them and the default error behavior are not.

### Breaking changes

- **The xml layer is typed with `@xmldom/xmldom`, not the TypeScript `dom`
  lib.** `tsconfig.json` no longer includes `"dom"` in `lib`, and the exported
  `XmlDocument` / `XmlElement` / `XmlElementCollection` now resolve to
  xmldom's `Document` / `Element` / `LiveNodeList<Element>` instead of the
  browser globals. This is what the library always parsed at runtime — only
  the types were wrong.

  Any consumer that types its callbacks against the dom globals will fail to
  compile with errors of the shape *"Type 'Element' is missing the following
  properties from type 'Element': getQualifiedName, isSupported"*. Fix by
  taking the aliases from the library instead of redeclaring them:

  ```diff
  - type XmlDocument = XMLDocument;   // TypeScript dom lib
  - type XmlElement = Element;
  + import type { XmlDocument, XmlElement } from 'pptx-automizer';
  ```

  Casts through the dom `Node` (`... as unknown as Node`) need to go as well;
  the parsed element is already the node type xmldom's `replaceChild` expects.

- **A throwing modification callback or an unresolvable element selector now
  fails the run** with a typed error, instead of logging and continuing. Pass
  `continueOnError: true` in the `Automizer` options to restore the previous
  lenient behavior.

- **`verbosity` semantics changed.** `0` now means *errors only* (it used to
  mean no output at all); `1` (default) adds warnings, `2` adds info. To
  silence the library completely, inject the new `NullLogger`.

- **`PlaceholderInfo.id` is typed `string`**, not `number`. The value has
  always been the raw `ph` attribute string; only the declaration was wrong.

- **Modification callbacks may return `Promise<void>`.** Signatures that
  previously declared `=> void` now declare `=> void | Promise<void>`, and
  async callbacks are awaited (they were silently not awaited before, which
  made cover images replace against a stale element).

- **Media files are deduplicated in the output** (#145). Identical images are
  written once and shared; decks that relied on a particular media part name
  or count will see different `ppt/media/*` entries.

### Added

- `logger` option plus `ILogger`, `ConsoleLogger`, `NullLogger` exports — route
  library output into your own logging stack.
- Typed errors: `AutomizerError` (base), `TemplateNotFoundError`,
  `SlideNotFoundError`, `ElementNotFoundError`, `ArchiveError`, `OutputError`,
  `CallbackError`. A missing template now names the directories that were
  searched instead of failing as `File not found: undefined` deep inside
  `FileHelper`.
- `modify.setOutline` for shape outlines (width, dash style, color) — see #188.
- `PtToEmu` / `EmuToPt` unit helpers, alongside the existing `CmToDxa` /
  `DxaToCm`.
- `ChartInfo`, `WorkbookData` and `ShapeOutline` are exported types.
- `htmlToMultiText` understands inline CSS, and handles soft line breaks in
  `setMultiText` (#186).
- `Modification.matchIdx` — address `c:dPt` / `c:dLbl` by their `<c:idx>`
  payload rather than by sibling position. See the chart fixes below.
- Concurrent `Automizer` instances are supported: `ContentTracker` and the
  logger are per-instance / async-scoped instead of module globals.

### Fixed

- **Per-point chart styles on non-contiguous categories were silently dropped**
  (regression in `3d6c452`, released in 0.8.2). `setPointStyles` addressed the
  `c:dPt` / `c:dLbl` *element slot* by category index, but the index is
  positional over existing siblings and the assert can only grow a collection
  by one per call. Styling categories 0 and 3 produced two `c:dPt` with
  `c:idx val="0"` — a duplicate of the first styled point — and lost the second
  style. Sparse style sets now resolve by `<c:idx>` and are created in
  ascending idx order. Affected every caller styling individual data points;
  in one production deck, 879 of 1224 charts carried duplicated `c:dPt`.

- **A styled series label fabricated a `c:dLbls` in every series** (regression
  in `0a45454`, released in 0.8.2). `seriesDataLabel` has marked its `c:dLbls`
  `isRequired: false` since 2022, meaning *modify if present, never create* —
  but the flag was never honored, and once `createElement` learned to build
  `c:dLbls` it began injecting a hardcoded label blob (14 pt, `accent1`,
  `showVal=1`) into templates that deliberately carried no data labels.
  `isRequired: false` now does what it says, and the hardcoded `dLbl.ts`
  template is deleted.

- `isRequired: false` is honored throughout `ModifyXmlHelper.assertElement`:
  when the element is absent it returns without creating or cloning.
- Failed asserts are reported again (warn for required tags, debug for skipped
  optional ones) — the diagnostic had been commented out, which is why both
  chart regressions shipped unnoticed.
- `XmlElements` builds empty shells and inserts them in schema order: `c:dPt`
  is `c:idx` + `c:bubble3D`, `c:dLbls` is empty, `c:dLbl` is `c:idx` plus an
  unopinionated `txPr` scaffold. Nothing is styled that the caller did not ask
  for, and the `c:dPt`-after-`c:dLbls` schema violation is gone.
- Chart worksheets handle empty cells and no longer emit duplicate addresses
  (#39).
- `write()` reported its duration with a `/600` divisor — summaries were wrong
  by ~40%. It is seconds now.
- Generic shapes copy their image relationships when imported.
- Hyperlink handling is more robust and validates its targets.
- Async shape modification callbacks are awaited, so cover images replace
  correctly when the placeholder is larger.

### Changed

- **A `Color` without a `value` no longer aborts point styling.**
  `ModifyColorHelper.normalizeColorObject` used to throw a `TypeError`
  (`color.value.indexOf`), which ended `setPointStyles` after the first point.
  Phase 1's hardening removed the crash — so a malformed color that previously
  affected one point now reaches *all* of them. Check callers that were
  (knowingly or not) relying on that abort.
- `pptxgenjs` is loaded lazily and only when `generate()` is used.
- `HasShapes` is decomposed, OOXML paths are centralized in `PptPaths`, and
  shape dispatch is typed. `Template` is split into `SourceTemplate` and
  `OutputTemplate` — internal classes, not part of the public surface.
- `IArchive` opens idempotently and no longer declares fake `async` methods.

### Internal

- CI on Node 20/22 (typecheck, lint, test); ESLint 9 flat config;
  `noImplicitAny` and `strictBindCallApply` enabled.
- Four-tier test model (`ROADMAP.md` Phase 5): tier-0 XML assertions via
  `expectXml`, tier-1 package invariants on every written archive, tier-2
  Dockerized OOXML schema validation (`yarn validate:pptx`), tier-3 visual
  regression against golden decks via `pptx-thumbnailer`.
- Guards for the two chart regressions above: a sparse point-style assertion
  (categories 0 and 3 of 15), a no-fabrication assertion for label-less
  series, a tier-1 invariant on the deleted label fingerprint, and a
  `chart-radar-labels` golden deck. The showcase test
  `modify-existing-chart-styled` asserts XML instead of a chart count.

---

## [0.8.2] and earlier

Not covered by this file; see the git history and the release notes on GitHub.
