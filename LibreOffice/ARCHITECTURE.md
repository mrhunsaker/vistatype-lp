# VistaType LP LibreOffice Architecture

## Decision

The conversion engine is the shared product core. Writer commands and a future
command-line application are adapters that supply a document and options to
the same feature functions. Conversion rules must not depend on menu state,
dialogs, active-window focus, or process startup details.

## Layers

```
Writer menus / toolbar ───────┐
                              ├──> Application services
Command-line driver ──────────┘          |
                                         v
                              VistaType conversion core
                                         |
                                         v
                                  LibreOffice UNO
                                         |
                                         v
                                  Writer document
```

### Conversion core

- Accept an explicit Writer document object and typed options.
- Return structured results: operations, counts, warnings, skipped objects,
  and errors.
- Avoid reading global UI state.
- Keep potentially destructive transformations opt-in.
- Do not silently reduce font sizes below the requested minimum.
- Keep platform-specific process and path code outside this layer.

### Writer adapter

- Validate that a component is a Writer document.
- Open, save, export, and close documents using UNO.
- Convert filesystem paths to UNO file URLs with UNO utilities.
- Provide a single location for UNO property capability checks and compatibility
  handling.
- Never overwrite an input file unless the caller explicitly requests it.

### Writer UI adapter (later)

- Obtain the active Writer document and current selection.
- Gather user options and display conversion reports.
- Call application services; do not implement conversion rules itself.

### Command-line adapter (later)

The CLI is a separate process controller. It starts or connects to LibreOffice,
then passes explicit input/output paths and conversion options to the shared
core through UNO.

Proposed commands (not implemented):

```text
vistatype convert INPUT OUTPUT --font-size 18 --page letter
vistatype cleanup INPUT OUTPUT
vistatype validate INPUT
vistatype batch INPUT_DIR OUTPUT_DIR --font-size 18
```

Initial command-line requirements:

- Use an isolated LibreOffice user profile per process/job to avoid profile locks
  and accidental connection to an interactive session.
- Bind the UNO listener to loopback only; do not expose an unauthenticated UNO
  socket to a network.
- Use a dynamically selected free port or a private pipe where supported.
- Start LibreOffice with `--headless --nologo --nodefault --nofirststartwizard`.
- Wait for the UNO service with a bounded timeout and terminate the owned process
  on failure or completion.
- Open documents hidden and read/write, with macros and external links disabled
  unless a specific workflow explicitly requires them.
- Write to a temporary output file, validate that it exists and is non-empty,
  then atomically move it into place where the filesystem supports this.
- Preserve the source file by default; reject input and output resolving to the
  same path unless `--in-place` is explicitly supplied.
- Return nonzero exit codes for invalid arguments, UNO startup failure,
  conversion failure, validation failure, and output-save failure.
- Emit a machine-readable JSON report as an optional output in addition to
  concise human-readable terminal messages.
- Support one file first; batch processing should reuse the same single-file
  service and isolate per-file errors.

## Runtime strategy

For in-process Writer macros, use the Python interpreter and UNO bridge supplied
by LibreOffice. A command-line driver may use an external Python only when it
can import a UNO bridge compatible with the running LibreOffice installation.
Do not assume the system Python automatically has UNO bindings. On Linux,
distribution packages may split Python scripting support from the main
LibreOffice package; detect this and provide installation diagnostics.

The preferred first CLI implementation is an external Python controller that
starts a dedicated headless LibreOffice process and connects over a loopback
UNO socket or private pipe. Macro URL invocation remains a secondary option for
already-installed extension deployments, not the primary batch interface.

## Testing strategy

- Unit-test pure option validation, path safety, result serialization, and
  command parsing without LibreOffice.
- Integration-test document open/convert/save against a real headless Writer
  process.
- Use temporary isolated profiles and temporary fixture copies.
- Test ODT and DOCX input, ODT output first; add DOCX/PDF export after
  round-trip behavior is characterized.
- Test Windows and Linux separately because executable discovery, profile paths,
  and Python/UNO packaging differ.

## Current boundary

This document records the architecture decision. The CLI process controller,
packaging, and user-facing commands are intentionally deferred until the
document conversion functions and their UNO integration tests are complete.
