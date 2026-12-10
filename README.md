# Solidworks Super Exporter

SolidWorks macro for batch exporting parts, assembly bodies, configurations and display states to STL, STEP, PDF and more, from one dialog.
Pick **what** to export and **which configurations**; the two choices combine the same way for every mode.

## Install

1. Put `SWExporter.swp` and `SWExporter.ini` in the same folder.
2. In SolidWorks: Tools > Macro > Run and pick `SWExporter.swp`.

Updating the code by hand (Tools > Macro > Edit):
- Module: select all of its code, replace it with `src/SWExporterMain.bas`.
- UserForm `frmSWExporter`: open its code window, replace everything with `src/frmSWExporter.txt`
  (the form stays empty in the designer; every control is created in code).
- Copy `SWExporter.ini` next to the `.swp`. Save the macro.

## What x Configurations

SWExporter asks two separate questions:

1. **Export** (section 1) - *what* to export. The choices depend on the open document.
2. **Configurations** (section 2) - *which configurations*: **Active configuration only** (default) or
   **All configurations (Config filter)**. This one setting applies the same way to every model mode and to the
   parts in a batch. **Config filter** (blank = all) narrows "All" down to the configurations you want.

| Document | Export | What you get (in each configuration of the scope) |
|---|---|---|
| Part | Each body | One file per ticked visible body. Hidden bodies are not listed; surfaces only with "Surface bodies". |
| Part | Whole part | The whole part. The list shows the configurations in scope; untick the ones you don't want. |
| Assembly | Whole assembly | The whole assembly. The list shows the configurations in scope. |
| Assembly | Each part | Each visible part once (per part + configuration), without bodies hidden in the assembly. |
| Assembly | Each body | One file per ticked visible body. Skips hidden, suppressed and envelope components (and everything under them) and hidden bodies. |
| Part / Assembly | Display states | Every visible body of each ticked display state, one file each, in every configuration of the scope that has the state. Repeats within a configuration are skipped. |
| Drawing | Each sheet | One file per ticked sheet. PDF as one file or one per sheet. (Configurations does not apply.) |
| Any | Batch (folder or files) | Every listed file. Parts: **Parts in batch** (Whole part / Each body) x Configurations. Assemblies export each part inside. |

The old "Each body x configuration" mode is now **Each body** + **All configurations**.

### When several configurations are in play

- **The list** has one row per body / part / display state, never one per configuration. Each row ends with the
  configurations it exists in, e.g. `Bracket  (configs: Default, Long)` or `Plate  (all configs)`. The caption above the
  list says how many configurations are in scope (hover it for their names). Whole part / assembly lists the configurations themselves.
- **The count** under the list shows the exports per configuration, e.g. `7 runs - Default: 3, Long: 2, Short: 2`.
- **File names** always contain the configuration name (`{file}_{config}_{body}`, `{file}_{ds}_{config}_{body}`), so files
  of different configurations never overwrite each other. For the parts of an assembly exported over several assembly
  configurations the assembly configuration is added too (`{file}_{asmconfig}_{config}_{body}`; the part's own
  `{config}` is left out when the part has a single configuration).
- **Dry run** opens the full list of planned, configuration-qualified file paths in Notepad (and shows the first few).

With one configuration (Active configuration only, the default) names are the same as before.

Reading the bodies / parts of other configurations means activating them, so for **Each body** and **Each part** with
**All configurations** the list is read when you pick the scope, tick Match case / Surface bodies, or press **Enter** in
Config filter (the count reminds you). The original configuration and selection are restored right away.
Changing Configurations, Config filter or Match case rebuilds the list and keeps your ticks.

### Folders

Two check boxes in **Output & naming** (section 4), both off by default and remembered in `SWExporter.ini`
(`[OPTIONS] ConfigFolders` / `DisplayStateFolders`):

| Folder per configuration | Folder per display state | Files go to |
|---|---|---|
| off | off | `<output>\file` |
| on | off | `<output>\<configuration>\file` |
| off | on | `<output>\<display state>\file` |
| on | on | `<output>\<configuration>\<display state>\file` |

"Folder per configuration" works for every model mode (also with one configuration: then everything goes into
`<output>\<active configuration>\`). In assembly modes the folder is the assembly's configuration; in a batch each
file's (part's) configuration. "Folder per display state" applies to Display states only. Folder names are cleaned of
characters Windows doesn't allow and created as needed. The configuration name stays in the file name too, so files
remain unique if you later flatten the folders. The log always goes to `<output>`.

### Display states

The list shows one row per display state. With **Active configuration only** it lists the active configuration's
states, all ticked. With **All configurations** it lists every state name found in the matching configurations, each
with the configurations that have it; states of the active configuration start ticked. Each ticked state is exported in
every configuration of the scope that has a state with that name; configurations without it are skipped and logged.

Example: a multibody part whose body "Bracket" has several configurations. With display states linked to configurations,
make `Main` (everything except Bracket) in the default configuration and `Bracket` (Bracket only) in every configuration.
Pick **All configurations** and tick both: you get one file per Main body, plus one Bracket file per configuration,
each named with its configuration. Add **Folder per configuration** + **Folder per display state** to get
`<output>\Default\Main\...`, `<output>\Default\Bracket\...`, `<output>\Long\Bracket\...`.

A body already exported in the same configuration (through another state) is skipped and logged; in another
configuration it is exported again (each configuration's output is complete).
The original configuration and display state are restored afterwards. Not available in Batch.

### Filters

**Filter** (Tick / Untick matches) and **Config filter** take several keywords: commas or semicolons separate
terms and a name matches if **any** term matches; spaces inside a term mean **all** words must appear.
`bracket, plate` matches either; `top cover` matches `Top_Cover_Plate` and `cover_top`. Match case applies to both.

## Form layout

1. **What to export**: Export box, short description, item list, All / None, count (per configuration)
2. **Configurations & filters**: Configurations (active / all), Config filter, name filter + Tick / Untick matches, Match case, Surface bodies, batch folder / files / subfolders / parts in batch (Batch only)
3. **Formats**: format list, drawing PDF one-file, STL/OBJ units, quality, binary
4. **Output & naming**: output location, folder, name template, if exists, Folder per configuration, Folder per display state
5. **Options**: dry run, write log CSV, then **Export** / **Close** bottom-right

Name tokens: `{file} {config} {asmconfig} {body} {ds} {sheet} {component} {date} {rev}` (`{displaystate}` = `{ds}`).
`{config}` = configuration of the exported model (for the parts of an assembly: the part's configuration);
`{asmconfig}` = configuration of the open assembly (in a part: same as `{config}`).
With your own template, include `{config}` (or `{asmconfig}`) yourself when exporting several configurations.

Defaults: only STEP AP214 is ticked, the CSV log is off, Configurations = Active configuration only, and both
folder options are off (change the ON/OFF flags in `SWExporter.ini`).
Formats: STL, STEP, IGES, x_t, SAT, 3MF, GLB, OBJ, PDF, eDrawings, DWG, DXF, JPG, PNG.

Inspired by Lenny Kikstra's DocExport. MIT license.
