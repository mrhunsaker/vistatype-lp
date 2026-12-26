# VistaType LP for LibreOffice — Implementation Plan

**Status:** Planning baseline  
**Target application:** LibreOffice Writer  
**Initial platforms:** Windows and Linux  
**Baseline release:** LibreOffice 26.8.3 (latest release as of 19 December 2026)  
**Implementation language:** Python using LibreOffice's bundled Python runtime and UNO API  
**Repository:** `mrhunsaker/vistatype-lp-for-libreoffice` (the original Word/VBA project is `mrhunsaker/vistatype-lp`)  
**Working branch:** `feature/libreoffice-port`  
**Scope location:** `LibreOffice/`

---

## 1. Purpose and product direction

Create a native LibreOffice Writer implementation of VistaType LP for transcribers and document producers who prepare large-print publications and braille-ready source documents.

This is a **parallel implementation**, not a mechanical VBA-to-Python translation. The existing Word version is the behavioral reference. The LibreOffice version must use Writer's document model, UNO services, styles, dialogs, extension framework, and platform conventions.

The first development phase keeps both implementations in this repository. LibreOffice-specific source, tests, packaging, documentation, and build instructions belong under `LibreOffice/`. Do not modify or reorganize the existing Word implementation as part of this port.

The longer-term goal is a self-contained LibreOffice project that can be hard-forked without requiring the Word codebase.

## 2. Baseline and platform assumptions

### 2.1 LibreOffice version

As of 19 December 2026, the official download and release-notes pages identify **LibreOffice 26.8.3** as the latest release. Use it as the primary development and acceptance-test baseline. Record the exact application version and bundled Python version in test reports; do not assume the Python version is identical across LibreOffice branches or vendor builds.

Official references:
- https://www.libreoffice.org/download/
- https://www.libreoffice.org/release-notes/

### 2.2 Supported operating systems

- Windows 10 or later, x86-64, with the official LibreOffice 26.8.x build.
- Linux x86-64, with the official LibreOffice build where practical; also test at least one current Debian/Ubuntu-family installation.
- Keep paths, file URLs, temporary directories, process launching, and installation logic platform-neutral.
- Do not assume that a Linux distribution package includes LibreOffice's Python scripting framework. Detect and document missing scripting support rather than failing silently.

### 2.3 Python and UNO policy

- Use the Python runtime and UNO bridge shipped with the target LibreOffice installation for in-process macros.
- Use UNO interfaces and services exposed by the installed LibreOffice version; avoid private implementation details where a published UNO interface exists.
- Do not require users to install a separate system Python or third-party packages for normal operation.
- Keep the core logic standard-library-only initially. Any dependency must be justified, licensed compatibly, and bundled or installed in a documented, reproducible way.
- External Python is a development/test option only. If used, it must connect to a running LibreOffice process through an explicitly configured UNO pipe or socket; it is not the default deployment model.
- Test the actual Python/UNO environment on Windows and Linux. The Python executable available in a terminal is not necessarily the interpreter that runs LibreOffice macros.

Official references:
- https://help.libreoffice.org/latest/en-US/text/sbasic/python/main0000.html
- https://help.libreoffice.org/latest/en-US/text/sbasic/python/running_scripts.html
- https://api.libreoffice.org/

## 3. Product principles and non-negotiable requirements

1. **Accessibility first.** Large-print output must never silently shrink text to force content onto a page. The user's requested minimum type size is a document invariant unless the user explicitly changes it.
2. **Preserve source content.** Operations must avoid deleting text, fields, bookmarks, hyperlinks, images, or semantic structure unless the operation explicitly promises to remove or replace them.
3. **Preview and confirmation for destructive operations.** Cleanup, conversion, bulk formatting, and reference-number transformations must provide a clear scope and a recoverable path.
4. **Undo-aware operations.** Use LibreOffice undo contexts where supported; otherwise create a safe document copy or transaction-like workflow and explain limitations.
5. **Native Writer behavior.** Use Writer styles, page styles, fields, tables, indexes, and document properties rather than emulating Word's internal structures.
6. **Cross-platform parity.** The same feature and saved document should behave consistently on supported Windows and Linux installations.
7. **No silent DBT assumptions.** VistaType prepares braille source material; Duxbury Braille Translator remains a separate application and its availability/platform support must be stated accurately.
8. **User-controlled automation.** No network calls, telemetry, automatic document uploads, or external services are required for core features.
9. **GPL continuity.** Preserve applicable GPL-3.0 licensing and original author attribution. Review notices for any reused source, fonts, images, or other assets before copying them.

## 4. Functional scope and feature inventory

The Word product description and source tree establish these functional areas. During discovery, map each Word command to its exact source module, form, inputs, outputs, side effects, and expected behavior. Do not infer behavior from button labels alone.

| Feature family | LibreOffice target behavior | Priority |
|---|---|---|
| Large-print document setup | Apply page size, margins, page styles, paragraph/character styles, and minimum type-size rules | P0 |
| Large-print template/profile | Provide reusable Writer styles and page-style presets; do not rely on a Word DOTX template | P0 |
| Document cleanup | Normalize selected or whole-document formatting with explicit scope and preview | P0 |
| Reference page numbers | Tag, find, validate, embed, and remove source-print page references while preserving text | P0 |
| Braille preparation | Prepare headings, lists, tables, symbols, Nemeth/UEB/EBAE conventions, and DBT-oriented source structure | P0 |
| DBT/BANA handoff | Produce and validate supported interchange/source formats; document external DBT requirements | P0 |
| Lists and bullets | Convert, normalize, and validate list structures without corrupting numbering | P1 |
| Tables | Convert and format tables, preserve cell content, and handle complex/merged cells safely | P1 |
| Table of contents | Normalize heading structure and configure TOC/index generation and formatting | P1 |
| Fill-in lines and forms | Create robust Writer-native fill-in structures that survive editing and export | P1 |
| Images | Resize, align, recolor where supported, and preserve aspect ratio and anchors | P1 |
| Columns and layout | Configure Writer sections/columns and validate readability constraints | P1 |
| DAISY/NIMAS/text sources | Import, inspect, repair, and normalize supported text-based sources | P2 |
| Validation and reports | Report missing structure, undersized text, inconsistent styles, and unsupported constructs | P1 |
| Preferences | Store user settings separately from document-specific settings | P1 |
| Help/about | Provide version, license, help, and diagnostic information | P2 |

**P0** means required for a usable first release. **P1** means the next functional expansion. **P2** means later scope after core workflows are stable.

### 4.1 Feature discovery deliverable

Before implementing each family, create a feature specification containing:
- Original Word ribbon/menu command and macro entry point.
- Related VBA modules and UserForms.
- User-visible inputs, defaults, validation, and confirmation behavior.
- Document objects changed and objects that must remain untouched.
- Representative input documents and expected output.
- Known Word-specific assumptions and proposed Writer-native equivalent.
- Test cases, including edge cases and undo/recovery behavior.
- Any behavior that cannot be reproduced exactly, with an explicit compatibility note.

The existing source-of-truth areas to inspect include `word/src/vba/`, `word/src/forms/`, `word/src/ribbon/`, `reference/forms-code/`, the root README, and the existing development documentation. Treat the reference material as read-only during this phase.

## 5. Proposed architecture

Use a layered architecture so document logic is testable independently from dialogs and menu wiring.

> **Current layout (2026-12-22).** The tree below is the original proposal and has not been adopted. The code actually lives in `LibreOffice/python/vistatype_lp/`: `large_print.py` (page/style setup), `conversions.py` (cleanup, tables, links, pipeline), `legacy_ports.py` (ports of the remaining VBA routines), `writer_util.py` (shared UNO helpers: unit conversion, style-name resolver, full-document paragraph walker, paragraph insertion, table neighbour lookup) and `macros.py` (script entry points). Tests are in `LibreOffice/tests/` (mock tests plus live tests that need `soffice`), and the audit tooling in `LibreOffice/audit/`. See `CHANGELOG.md` and `docs/parity-audit.md`.

```
LibreOffice/
  README.md
  IMPLEMENTATION_PLAN.md
  ARCHITECTURE.md
  requirements.md
  src/
    python/
      vistatype/
        __init__.py
        entrypoints.py
        core/
          context.py
          errors.py
          logging.py
          settings.py
          transactions.py
        writer/
          document.py
          selection.py
          styles.py
          page_layout.py
          text_ranges.py
          tables.py
          images.py
          fields.py
          indexes.py
        features/
          large_print/
          cleanup/
          reference_pages/
          braille/
          lists/
          tables/
          images/
          toc/
          importers/
        ui/
          dialogs/
          commands.py
          messages.py
        platform/
          paths.py
          compatibility.py
    extension/
      description.xml
      Addons.xcu
      Protocol.xcu
      META-INF/
      python/
  tests/
    unit/
    integration/
    fixtures/
    expected/
  packaging/
    build_oxt.py
    install-linux.sh
    install-windows.ps1
  docs/
    user-guide/
    developer/
    feature-specs/
  examples/
  CHANGELOG.md
  LICENSE
```

This is a target layout, not a requirement to create empty directories immediately. Add modules when the corresponding feature is ready.

### 5.1 Layer responsibilities

- **Entry points:** thin UNO-callable functions; validate the active component and dispatch to application services.
- **Core:** shared configuration, logging, errors, selection context, undo/transaction helpers, and feature-independent validation.
- **Writer adapters:** small wrappers around UNO document, text, style, page-style, table, image, field, and index services. Keep raw UNO calls concentrated here.
- **Feature services:** document transformations and validation rules. Keep user-interface code out of transformation algorithms.
- **UI:** native extension menus/toolbars and UNO dialogs. UI gathers options and displays results; it does not own document transformation logic.
- **Platform:** OS-specific paths, installation discovery, file operations, and diagnostics.
- **Tests:** unit tests for pure Python rules plus integration tests that run against a real LibreOffice process.

### 5.2 UNO interaction model

- In-process Python macros receive or obtain the current component through the UNO script context and use the document model.
- Check that the active component is a Writer document before running Writer commands.
- Distinguish text selection, cursor position, table-cell selection, and whole-document scope.
- Use supported UNO interfaces/services and property sets; query interfaces where necessary and handle absent optional properties.
- Prefer style-level changes when the desired result is semantic and reusable; use direct formatting only when the feature explicitly requires it.
- Use Writer's built-in fields, indexes, page styles, sections, and table structures where they fit the feature.
- Use dispatch commands only when the operation is genuinely an application command; use UNO document services for structured transformations.
- Avoid long-running work on the UI thread. For initial releases, keep operations bounded and show progress for expensive scans.
- Handle read-only documents, protected sections, tracked changes, hidden text, headers/footers, footnotes/endnotes, frames, and selections explicitly.

### 5.3 User interface

Provide a top-level **VistaType LP** menu and a small, task-oriented toolbar. Organize commands into:
- Large Print
- Braille Preparation
- Reference Page Numbers
- Document Cleanup
- Tables and Lists
- Images and Layout
- Validation
- Settings and Help

Use native LibreOffice extension configuration (for example, `Addons.xcu`) for menu/toolbar integration and UNO script entry points for command execution. Do not attempt to recreate Microsoft's Ribbon XML or replace the user's existing menus/toolbars.

Dialogs should:
- Use clear labels and accessible keyboard navigation.
- State whether the command affects selection, current paragraph, current table, or entire document.
- Offer safe defaults and explain irreversible effects.
- Remember user preferences without silently changing document content.
- Return actionable error messages and diagnostic details.

## 6. Packaging and installation

### 6.1 Extension format

Package the application as a LibreOffice extension (`.oxt`, a ZIP-based extension package) containing Python scripts, extension metadata, menu/toolbar configuration, icons, and license/help resources.

Use the LibreOffice Extension Manager for initial installation and removal. Prefer user-level installation; do not require administrator rights for ordinary users.

### 6.2 Cross-platform requirements

- Resolve the LibreOffice user profile and extension directories through documented mechanisms; never hard-code a single profile path.
- Normalize path separators and convert filesystem paths to/from UNO file URLs using UNO utilities.
- Keep per-user settings in the LibreOffice user profile, not in the installation directory.
- Make install, update, and uninstall idempotent.
- Do not overwrite unrelated user configuration.
- Document Linux distribution differences, including optional Python scripting packages.
- Test both clean install and upgrade from the previous extension version.

### 6.3 Build output

The build should produce a versioned extension artifact, for example:
`dist/VistaType-LP-LibreOffice-0.1.0.oxt`.

The extension package must be reproducible from tracked source. Do not commit generated build output unless the repository's release policy later requires it.

## 7. Implementation phases and exit criteria

### Phase 0 — Discovery and behavioral specification

**Work**
1. Inventory Word commands, VBA modules, forms, ribbon controls, and document templates.
2. Group commands by workflow and identify shared helper routines.
3. Document input/output examples for large-print, braille preparation, cleanup, and reference page numbers.
4. Identify Word-only features, DBT dependencies, file formats, fonts, and licensing constraints.
5. Build a feature parity matrix: equivalent, approximate, redesigned, unsupported, or deferred.

**Exit criteria**
- Every user-visible command is accounted for.
- P0 feature behavior is specified.
- Known incompatibilities and dependencies are documented.
- Representative test documents are available.

### Phase 1 — UNO foundation and extension skeleton

**Work**
1. Create the Python package, extension metadata, and a minimal `.oxt` build.
2. Add a VistaType LP menu with About and Diagnostics commands.
3. Add active-Writer-document detection and selection/context helpers.
4. Add centralized logging, exception reporting, settings, and version reporting.
5. Add a safe undo/transaction abstraction and document-copy test helpers.
6. Verify installation, execution, upgrade, and removal on Windows and Linux.

**Exit criteria**
- Extension installs and loads on both platforms.
- Menu commands run inside Writer.
- Invalid component and missing Python scripting support are handled clearly.
- No external Python installation is required by end users.

### Phase 2 — Large-print foundation

**Work**
1. Define named page-style presets and reusable paragraph/character styles.
2. Implement page size, margins, orientation, and layout settings.
3. Implement minimum font-size validation across document content, including tables, headers/footers, footnotes, frames, and text boxes where technically accessible.
4. Add a report listing content that violates the configured minimum.
5. Implement a large-print setup wizard with explicit scope and preview/confirmation.

**Exit criteria**
- A user can create a large-print Writer document without Word.
- The requested minimum text size is not silently reduced.
- Repeated runs are predictable and do not accumulate unwanted direct formatting.
- Tests cover body text, tables, headers/footers, and mixed styles.

### Phase 3 — Cleanup and structural normalization

**Work**
1. Inspect Word cleanup routines and map each to Writer styles and properties.
2. Implement selection-only and whole-document cleanup modes.
3. Normalize whitespace, paragraph spacing, style usage, and supported direct formatting.
4. Preserve hyperlinks, fields, bookmarks, lists, tables, and non-text objects.
5. Provide a validation report and safe recovery behavior.

**Exit criteria**
- Cleanup has documented scope and predictable output.
- Tests demonstrate content preservation.
- Destructive transformations are undoable or use a recoverable copy.

### Phase 4 — Braille and DBT preparation

**Work**
1. Specify the Writer structures and export formats expected by DBT workflows.
2. Map BANA template selection, UEB/EBAE, Nemeth math, bullets, headings, tables, and special symbols.
3. Implement structural validation and targeted preparation commands.
4. Create sample source documents and expected DBT handoff outputs.
5. Document external DBT installation, version, platform, and licensing assumptions.

**Exit criteria**
- Supported source documents meet the documented DBT handoff requirements.
- Unsupported constructs are reported rather than silently altered.
- A qualified braille transcriber can review sample outputs against the applicable transcription rules.

### Phase 5 — Reference page numbers

**Work**
1. Define a robust representation for source-print page references using Writer-native fields/bookmarks or another documented structure.
2. Implement automatic tagging where reliable and manual tagging for ambiguous cases.
3. Implement list, validate, embed, and remove operations.
4. Preserve original text and distinguish source-print references from Writer's own page numbering.
5. Test repeated references, ranges, section boundaries, headers/footers, and edited documents.

**Exit criteria**
- Reference numbers can be identified, validated, and safely round-tripped.
- Source pagination is not confused with output pagination.
- Manual correction is possible.

### Phase 6 — Tables, lists, TOC, images, and forms

**Work**
1. Port table and list workflows using Writer-native objects.
2. Configure heading styles and table-of-contents generation.
3. Implement image resizing, alignment, anchoring, and supported recoloring.
4. Implement fill-in lines and form structures that survive save/reopen and export.
5. Add multi-column and page-layout utilities.

**Exit criteria**
- Each feature has a specification, integration tests, and sample documents.
- Complex tables, merged cells, anchored images, and multi-page layouts are covered.
- Accessibility and minimum-type-size checks include these objects.

### Phase 7 — Importers, validation, documentation, and release readiness

**Work**
1. Add DAISY/NIMAS and supported text-source workflows based on verified formats.
2. Complete document validation and readable reports.
3. Write user installation, update, uninstall, and troubleshooting documentation.
4. Add developer setup, architecture, test, and packaging documentation.
5. Run cross-platform regression and real-transcriber acceptance testing.
6. Prepare release notes and a signed/verified extension artifact if signing is adopted.

**Exit criteria**
- P0 and agreed P1 features pass acceptance tests.
- Windows and Linux installation and usage guides are complete.
- Known limitations are documented.
- A clean build produces an installable extension.

## 8. Testing strategy

### 8.1 Test layers

1. **Pure Python unit tests:** parsing, normalization, rule evaluation, settings validation, and other logic that does not need UNO.
2. **UNO integration tests:** launch a real LibreOffice process with an isolated user profile, create/open Writer documents, run macros, inspect resulting properties/content, save, close, and reopen.
3. **Golden-document tests:** compare structural properties and extracted content against approved expected results. Avoid relying only on binary file comparisons because ODT packages can contain nondeterministic metadata.
4. **Manual acceptance tests:** verify dialogs, keyboard navigation, menu integration, undo behavior, visual layout, and assistive-technology usability.
5. **Cross-platform matrix:** run the same fixtures on Windows and Linux with the target LibreOffice build.

### 8.2 Required test corpus

Create fixtures for:
- Plain prose and mixed character formatting.
- Multiple page styles, sections, columns, and page breaks.
- Tables including merged cells and nested content.
- Headers, footers, footnotes, and endnotes.
- Images with inline and anchored placement.
- Lists with multiple levels and interrupted numbering.
- Fields, hyperlinks, bookmarks, cross-references, and TOCs.
- Tracked changes and comments.
- Non-English text, Unicode symbols, math, and braille-related notation.
- Large documents and malformed or partially structured imports.

Use synthetic or appropriately licensed documents. Do not add confidential production documents to the repository.

### 8.3 Quality gates

- No silent loss of text or semantic objects in supported operations.
- No unreported font-size reduction below a configured large-print minimum.
- No platform-specific path assumptions.
- No uncaught exceptions presented as successful completion.
- No external network requirement for core features.
- Test failures must include LibreOffice version, OS, and relevant UNO diagnostics.

## 9. Development workflow and Git policy

- Keep all work on `feature/libreoffice-port` until a deliberate review or merge.
- Commit each coherent milestone separately; do not mix unrelated feature work.
- Keep Word source and binaries unchanged unless a separate task explicitly requires a change.
- Use commit prefixes such as `docs(libreoffice):`, `feat(libreoffice):`, `test(libreoffice):`, and `build(libreoffice):`.
- Keep generated artifacts under `LibreOffice/dist/` and ignore them by default.
- Add a concise change log as implementation begins.
- Do not create a second repository or hard fork during this phase.
- Before a future hard fork, verify license notices, self-contained build instructions, history strategy, and removal of accidental dependencies on the Word project.

## 10. Initial milestone sequence

| Milestone | Deliverable | Definition of done |
|---|---|---|
| M0 | Discovery and feature inventory | P0 command specifications and parity matrix |
| M1 | Extension skeleton | Installs and runs on Windows and Linux |
| M2 | Large-print MVP | Page/style presets and minimum-size validation |
| M3 | Cleanup MVP | Safe cleanup and preservation tests |
| M4 | Braille preparation MVP | Documented DBT handoff and validation |
| M5 | Reference page MVP | Tag, list, validate, embed/remove workflow |
| M6 | Feature expansion | Tables, lists, TOC, images, forms |
| M7 | Release candidate | Regression, documentation, packaging, acceptance |

Milestones are capability gates, not calendar estimates. Estimate implementation time only after Phase 0 has mapped the actual VBA workflows and UNO feasibility.

## 11. Risks and decisions to resolve

| Risk / decision | Mitigation or required investigation |
|---|---|
| UNO API differences from Word object model | Use feature specifications and Writer-native design; do not port VBA mechanically |
| Python scripting support varies by Linux distribution | Detect runtime capability and document distribution-specific packages |
| UNO Python runtime differs across builds | Test actual bundled runtime; avoid external dependencies |
| DBT integration and platform availability | Define a file-based handoff first; validate with real DBT users |
| Braille rules are domain-specific | Require review by qualified transcribers; do not encode unverified assumptions |
| Writer document structures are complex | Test tables, frames, fields, sections, headers, footnotes, and tracked changes |
| Font availability changes layout | Document font requirements and test fallback behavior |
| Large-print invariant is difficult to enforce globally | Scan all supported text containers and report unsupported/uninspectable areas |
| Extension UI differs from Word Ribbon | Design a compact native menu/toolbar workflow |
| Existing repository contains Word-specific build assumptions | Keep LibreOffice build and packaging isolated under this folder |
| Licensing of fonts/assets and reused code | Audit before copying; preserve GPL and third-party notices |

### Decisions for the first implementation session

1. Confirm the initial P0 feature set after inspecting the original macro inventory.
2. Decide whether the first release supports only Writer documents (`.odt`) or also actively supports DOCX input/output workflows.
3. Define the minimum large-print font-size policy and whether it is a warning, enforcement rule, or configurable profile.
4. Select the first DBT handoff format and test it with a real DBT workflow.
5. Decide whether a compact menu is sufficient for MVP or whether a toolbar is required in the first build.

## 12. Definition of the first usable release

The first usable release should not attempt to reproduce every Word command. It should deliver a reliable, native Writer workflow that can:

- Install as an extension on Windows and Linux.
- Set up a large-print document using reusable styles and page presets.
- Detect and report text below the configured minimum size in supported document regions.
- Clean up common source-document formatting without losing content.
- Prepare a documented subset of braille-ready source structures for DBT.
- Tag and validate source-print page references.
- Provide clear menus, help, diagnostics, and installation instructions.

Only after those workflows pass real-world acceptance testing should the project expand toward full feature parity.

---

## References

- VistaType LP source repository: https://github.com/mrhunsaker/vistatype-lp
- LibreOffice download and latest release: https://www.libreoffice.org/download/
- LibreOffice release notes: https://www.libreoffice.org/release-notes/
- LibreOffice Python Scripts help: https://help.libreoffice.org/latest/en-US/text/sbasic/python/main0000.html
- LibreOffice Python script execution: https://help.libreoffice.org/latest/en-US/text/sbasic/python/running_scripts.html
- LibreOffice UNO API reference: https://api.libreoffice.org/
- LibreOffice extension development wiki: https://wiki.documentfoundation.org/Documentation/DevGuide/Extensions
