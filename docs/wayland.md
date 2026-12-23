# GenOffice on Wayland

Electron selects its display backend automatically. The Linux build honors
`--ozone-platform=wayland` and `--ozone-platform=x11` for comparison. Close
other instances using the same profile before switching backends. Desktop
launchers can pass one or more local file URLs using `%U`.

## Window controls

- Drag a document tab above or below the strip and release it to open a
  separate window. Drag back before releasing to cancel. To return an editor,
  open the tab list at the right of the main window and choose **Move Back to
  Tab Bar**, then the document title. The same editor view moves with its edits.
- **Arrange All** separates Docs tabs and leaves placement to the compositor.
  **Merge All Windows** brings the Docs views back. In a floating desktop,
  arrange the windows with the desktop's own shortcuts.
- With two displays, Presenter View opens a movable audience window. Move it
  to the desired output, then press **F11** with that window focused, or use
  **Audience Fullscreen** in the presenter toolbar. Toggle again to move it.
  Unplugging down to one display closes the audience view.
- Interface zoom is independent of output scaling. Keep the desktop scale
  and adjust interface size in the View menu. Window sizes are saved separately
  from X11 positions.

## Testing

Build the workspaces with `npm ci` and `npm run build:all` on a Linux system
with the Rust toolchain. From a Wayland session run

```sh
npm run test:e2e -- tab-tear-off-dock.spec.ts wayland-input.spec.ts wayland-update.spec.ts
```

The tests launch isolated profiles. The input test sends composition events.
For a manual input-method check, rename a tab using a Chinese IME. Confirm a
candidate with Enter, verify the field stays open, then press Enter again to
commit. Repeat in the author field and try Escape during a search composition.

For a physical display check, move the audience window between outputs with
different scales. Verify navigation, fullscreen and unplug while the presenter
keeps its document open. The unit tests simulate display changes.
