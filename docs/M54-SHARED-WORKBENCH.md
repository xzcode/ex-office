# M54 first candidate — shared editor workbench

## Changes

Real sandboxed desktop baseline at 880 px showed Home ribbons measuring
2022 px (Doc), 1748 px (Xls), and 1286 px (PPT), with only a thin native
horizontal scrollbar. Doc also had redundant outer body scrolling.

- Constrain the shell to its viewport while keeping actual document,
  sheet, slide and inspection viewports scrollable. Compact titlebar and
  document header controls at narrow widths; preserve branded colors.
- Add logical previous/next ribbon paging only when commands overflow,
  group-edge alignment, shift-wheel support, disabled boundary states,
  and per-document/per-ribbon-tab position restoration. Resize observers
  are detached before renderer replacement.
- Reuse keyed document-tab DOM nodes instead of rebuilding all tabs
  on each chrome refresh. Selected-tab reclick is a no-op; closing a
  background document does not recreate the active editor; adjacent
  selection after active close, roving keyboard navigation and document
  switcher (including overflowing tabs).
- Rank actual available ribbon commands by label relevance, identifier,
  group and per-document recent use. Combobox/listbox active descendant
  semantics and actual control focus/activation; no hidden cloned commands.
- A pending close suspends RTD polling but does not disconnect the file
  capability until the user confirms closing. Cancel retains live data.
- Three new public labels translated in all 22 UI locales.

## Verification

Actual narrow-window Electron screenshots inspected for all three
editors and Arabic RTL/dark Sheets. Native smoke checks viewport geometry,
no duplicate IDs, ribbon paging/restoration across selection and collapse,
stable tab identity and active editor preservation, document switcher,
keyboard navigation, command input focus, actual formula calculation and
native XLSX save. Earlier local RTD helper extended with a canceled native
close and continued live-feed update. Pure navigation/ranking tests and
complete translation catalog validation. Packaged verification includes
the same native helper. Full local check 996/996, zero failures/skips; typecheck, architecture and build passed. Final sandboxed three-editor native smoke and extended local RTD canceled-close/live-refresh/native-save test both passed.

This is the first shared-workbench polish batch. Per-editor command
layout, gallery/contextual ribbon, richer document/page/slide workflows
and reference MS Office visual/accessibility/physical IME comparison
remain subsequent work. No public release, schema, or version change.
