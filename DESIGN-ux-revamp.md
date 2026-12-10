# SWExporter UX revamp - design

> Sections 1-4 describe the first UX revamp and are kept as history. The current design is
> **"Consolidation (Dec 2026)"** further down: What (Export box) x Configurations (one shared scope).
> Mode 2 (Each body x configuration) and the Display-states-only "Configurations" drop-down no longer exist.

## 1. Mode set (ids kept numeric; nothing is persisted between runs)

| id | constant          | Part label                         | Assembly label                        | Drawing      |
|----|-------------------|------------------------------------|---------------------------------------|--------------|
| 0  | MODE_BODIES       | Each body                          | Each body                             |              |
| 2  | MODE_CFGBODIES    | Each body x configuration          | -                                     |              |
| 1  | MODE_CONFIGS      | Whole part (per configuration)     | Whole assembly (per configuration)    |              |
| 5  | MODE_COMPONENTS   | -                                  | Each part                             |              |
| 8  | MODE_DISPSTATES   | Display states                     | Display states                        |              |
| 3  | MODE_SHEETS       |                                    |                                       | Each sheet   |
| 4  | MODE_BATCH        | Batch (folder or files)            | same                                  | same         |

Order in the box: Part = Each body, Each body x configuration, Whole part, Display states, Batch.
Assembly = Whole assembly, Each part, Each body, Display states, Batch (defaults unchanged:
first row = what was first before).

Retired ids: 6 (Components x bodies) and 7 (Visible bodies). `NormalizeMode()` maps both to
MODE_BODIES, so a caller passing an old id still works.

- Part "Each body" = old Bodies = old Visible bodies (they ran the same code). The list shows
  the visible bodies, all ticked. Hidden bodies are NOT listed (safer: hidden bodies are
  usually tool/reference bodies). Surface bodies only when "Surface bodies" is ticked.
- Assembly "Each body" = old Visible bodies, unchanged: walk from the root component, skip
  hidden/suppressed/envelope components (and children) and hidden bodies, one file per body.
  Old "Components x bodies" folds into it (it was the same output, listed per part).
- Batch "Parts in batch" keeps MODE_CONFIGS / MODE_BODIES / MODE_CFGBODIES.

## 2. One-line description (label under the mode box + tooltip)

- Each body (part): One file per ticked body of the active configuration. Only visible bodies are listed; tick Surface bodies to add surfaces.
- Each body x configuration: One file per visible body in every ticked configuration.
- Whole part: One file of the whole part per ticked configuration.
- Whole assembly: One file of the whole assembly per ticked configuration.
- Each part: One file per visible part (each part + configuration once). Bodies hidden in the assembly are left out.
- Each body (assembly): One file per ticked visible body. Hidden, suppressed and envelope components and hidden bodies are skipped.
- Display states: Every visible body of each ticked display state as its own file. One row per state; Configurations (section 2) = active only or all (Config filter). Repeats are skipped.
- Each sheet: One file per ticked sheet (PDF: one file or one per sheet).
- Batch: Every file in the list; parts split per "Parts in batch".

## 3. Form layout (all built in code; section headers = bold label + 1pt line)

```
+-- 1 What to export ---------------+-- 3 Formats -----------------------+
| Mode [combo..............] [?]    | [format list               ]       |
| description (2-3 lines)           | [ ] Drawing PDF: one file          |
| Items label                       | Units [mm] Quality [Fine]          |
| [item list                ]       | [x] Binary STL                     |
| [All] [None]  3 of 8 ticked       +-- 4 Output & naming ---------------+
+-- 2 Scope / filters --------------+ Output [Next to file    ]          |
| Filter [....] [ ] Match case      | Folder [..............] [...]      |
| [Tick matches] [Untick matches]   | Name   [..............]            |
| [ ] Surface bodies                | token hint                         |
| Config filter [.........]         | If exists [Auto-number]            |
| Batch folder [.......] [...]  (*) +-- 5 Options -----------------------+
| [ ]Subfolders [Refresh][Add...](*)| [ ] Dry run  [ ] Write log CSV     |
| Parts in batch [........]     (*) |                                    |
+-----------------------------------+------------------------------------+
| status ...........................              [Export] [Close]      |
```
(*) visible only in Batch. Config filter enabled in Batch and Display states.
Surface bodies enabled for body modes, Display states and Batch. PDF one-file enabled for
Each sheet / Batch; STL units/quality/binary disabled for Each sheet.
Creation order = tab order (left column top-down, then right column, then buttons).
Frames not used: plain labels are less error-prone (no frame.Controls, no offsets).

## 4. Display states mode

Item list (one or two rows per display state name, union over all configurations):
```
Display state rows:
  [x] Bodies-all      -  active config (Default)
  [ ] Bodies-all      -  each configuration
  [x] Variant-body    -  active config (Default)
  [ ] Variant-body    -  each configuration
  [ ] Other-state     -  each configuration (not in active config)
```
Key = "A" or "E" & Tab & state name. All "active config" rows start ticked.
Each configuration means every configuration matching Config filter (blank = all).
Neil's example: tick "Bodies-all - active config" and "Variant-body - each configuration".

Count label: "4 of 10 ticked / 5 runs, 1 skipped" (runs = configuration x state visits).
Dry run gives the exact file list.

Run (part):
1. Plan = list of (config, state, oneCfg). Active-config visits first, then the other configs
   in model order. If both rows of a state are ticked, "each" wins (no double visit).
   Pairs where that config has no state of that name are skipped and logged.
   (Linked display states: names differ per config; shared states: same names everywhere.)
2. For each visit: ShowConfiguration2 (if needed), Configuration.ApplyDisplayState, redraw, then
   check that GetDisplayStates()(0) (the active state) is the one we asked for; otherwise
   log FAILED and skip.
3. Visible bodies (IBody2.Visible via GetBodies2(..., True)), surfaces per option.
   Dedupe key config + body name; repeats are logged "SKIPPED: duplicate ...".
4. Remaining bodies go through the existing ExportBodies (body selection = those names).
5. Cleanup (also on error/cancel): restore original configuration, then original display
   state, then selection.

Assembly: the same plan; each visit applies the assembly display state and then runs the
existing visible-bodies walk (VisibleBodyMap) and ExportAsmPart with a strict body filter.
Dedupe key = part path + referenced config + body. {config} stays the part's configuration.

Naming: new token {ds} (alias {displaystate}). Automatic name = {file}_{ds}_{config}_{body};
_{config} is dropped when that state is exported in one configuration only (or the model has
one configuration). CleanName sanitises as before.

Batch: Display states not offered in Batch (needs per-file picks).


## Consolidation (Dec 2026) - supersedes the mode table in section 1

The form now asks two independent questions instead of offering combined modes.

**What** (Export box, ids unchanged): part = Each body (0, still the default), Whole part (1),
Display states (8), Batch (4); assembly = Whole assembly (1, default), Each part (5), Each body (0),
Display states (8), Batch (4); drawing = Each sheet (3), Batch (4). Id 2 is retired.

**Configurations** (one shared drop-down, section 2): `CFGSCOPE_ACTIVE` (0, default) or `CFGSCOPE_ALL` (1, every
configuration matching Config filter, active first). `ScopeConfigs()` turns it into the list of run configurations.
It applies to Whole (the list = those configurations), Each body, Each part (assembly configurations), Display
states and the parts in Batch. Not to Each sheet.

Why two values and not "Active / All / Ticked": a "Ticked" scope would need a second configuration list next to the
item list, which a plain ListBox form cannot show cleanly. Config filter (multi-keyword: `Default, Long` = exactly
those) already picks any subset, and in Whole the list itself is the configuration list, so unticking rows is the
"ticked" scope there. Two values keep the control identical in every mode.

**Run configuration.** Every visit has one: the configuration of the exported document (assembly modes: the assembly's
configuration; batch: each file's / part's). Module state: `mRunCfg`, `mMultiCfg` (more than one visited),
`mCfgLocked` (an outer loop - `ExportAssemblyRun`, `ExportDisplayStates` - owns them; otherwise `ExportModel` sets them).
- Each configuration is a complete, independent run. Display-state duplicates are skipped within one run configuration
  only (dedupe key starts with it), so "Folder per configuration" folders are complete.
- Automatic name: `{file}[_{ds}][_{asmconfig}][_{config}][_{body}]`. `{config}` is kept whenever `mMultiCfg`; when only one
  configuration is visited it is dropped exactly where it was dropped before (top-level Each body / Display states,
  single-config models, drawings), so single-config names are unchanged. `{asmconfig}` (new token = run configuration)
  is added for parts of an assembly when several assembly configurations are visited.
- Rule chosen for folders: the configuration stays in the file name even inside a configuration folder (files stay
  unique when folders are flattened; one rule, no exceptions). Auto-number still guards against any clash.
- Folders: `<output>[\<run configuration>][\<display state>]` (`gCfgFolders`, `gDsFolders`); `SafeFolderName()` cleans
  both; the log root (`mFirstOutDir`) is always `<output>`.

**Item list.** One row per thing, never one per configuration. `ScanItems()` reads bodies / parts in each configuration
in scope (activating them, then restoring configuration + selection) and returns key -> configurations; the form
appends `(configs: A, B)` / `(all configs)` when more than one configuration is in scope. Display states use
`ConfigDisplayStates` per configuration (no activation). Keys are unchanged (body name; "path|cfg" & Tab & body;
"path|cfg"; state name; configuration name), so the export side matches rows by key in each configuration.
Because scanning activates configurations, Config filter typing does not rescan Each body / Each part on every
keystroke: Enter (or Export, which refreshes and asks to confirm) does. Refills keep ticks by key (`mPrev`).

**Count label** (own full-width row): "n of m ticked" + "N runs - Cfg1: a, Cfg2: b" when more than one configuration is
involved (Display states: from `DisplayStatePlan`, plus "k skipped").

**Dry run** lists every planned path: `ShowDryRunList()` writes them to `%TEMP%\SWExporter_dryrun_<stamp>.txt`
(not into the output folder) and opens Notepad; the result box shows the first three.

**Batch.** "Parts in batch" = Whole part / Each body; Configurations decides active vs all (Config filter). Assemblies in
a batch stay in their active configuration; "All" there means all configurations of each part, as before.

**Layout.** Section 2 is "Configurations & filters" (Configurations, Config filter, Filter, Tick/Untick, Match case,
Surface bodies, batch rows). Both folder check boxes sit at the bottom of section 4. The count label moved to its own
row under All / None. Left column ends at y = 518, right column at 450; buttons below both. Nothing overlaps.

## Revision 2 (Nov 23)
Display states list = one row per state name; scope comes from the "Configurations" drop-down in section 2
(Active configuration only | All configurations (Config filter)). Filters are multi-keyword: commas/semicolons = any,
spaces = all. ApplyDisplayState is always called on a fresh active configuration and its return value is trusted.
See CHANGES-ux-revamp.md, "Revision 2".
