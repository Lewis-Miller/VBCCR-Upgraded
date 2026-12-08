# VBCCR-Upgraded

An upgraded Std-EXE edition of **Krool's Common Controls Replacement (`VBCCR`)** for Visual Basic 6, expanded to **37 Unicode-aware Win32 / ComCtl32 / GDI+ controls** built around a minimal 5-file drop-in core.

> **Upstream Credit:** Based on Krool's [VBCCR](https://github.com/Kr00l/VBCCR) (CommonControls Replacement) project. This repository is a **Std-EXE focused** fork/edition and is **not binary-compatible** with `VBCCR18.OCX`.

---

## Highlights & What Is New

### 4 Brand-New Controls (`New Controls` Menu in Demo)

All four new controls can be explored interactively in [`Demo/ComCtlsDemo.vbp`](Demo/ComCtlsDemo.vbp) under the **`New Controls`** top-level menu (`New Controls -> ScrollBar Demo...`, `ScrollViewport Demo...`, `GDIPicture Demo...`, `ToggleSwitch Demo...`):

1. **`GDIPictureBox` & `GDIPicture`** (`Builds\GDIPicture\`)
   - Modern GDI+ image control and standalone `GDIPicture` class supporting PNG, JPEG, GIF, BMP, TIFF, ICO, and alpha-channel transparency without external DLL wrappers.
   - Includes a refcounted `GdiplusStartup`/`GdiplusShutdown` lifetime manager (`GDIPictureBase.bas`), ARGB color helpers, encoder CLSID lookup, memory `IStream` loading, zero-lock Unicode file reading, and `PPGDIPictureBoxGeneral.pag`.
2. **`ScrollBar`** (`Builds\ScrollBar\`)
   - Standalone Unicode/ComCtl32-themed horizontal and vertical scrollbar control (`ScrollBar.ctl` + `PPScrollBarGeneral.pag`) with 32-bit `Min`/`Max`/`LargeChange`/`Value` support and smooth thumb tracking.
3. **`ScrollViewport`** (`Builds\ScrollViewport\`)
   - Scrollable container UserControl (`ScrollViewport.ctl` + `PPScrollViewportGeneral.pag`) for hosting child VB6/VBCCR controls with automatic or manual scrollbars, mouse-wheel scrolling, and smooth viewport panning.
4. **`ToggleSwitch`** (`Builds\ToggleSwitch\`)
   - Modern Windows-style on/off toggle switch UserControl (`ToggleSwitch.ctl` + `PPToggleSwitchGeneral.pag`) with customizable colors, labels, keyboard navigation, and smooth visual state rendering.

---

### Core Upgrades & Bug Fixes

- **Minimal 5-File Drop-In Core:** Every one of the 37 controls compiles and runs standalone with just `OLEGuids.tlb`, `Builds\IWinSubclass.cls`, `Builds\modSubclass.bas`, `Builds\VTableHandle.bas`, and `Builds\ComCtlsBase.bas` (plus the control's own folder). Controls have **zero dependency** on `Common\Common.bas`, `Common\VisualStyles.bas`, or `Builds\CommonDialog.cls`.
- **IDE-Safe ComCtl32 Subclassing (`IWinSubclass` / `modSubclass.bas`):** Replaces legacy `ISubclass` and `IDEStop` IAT hooks with `comctl32.dll` ordinals `#410`-`#413` (`SetWindowSubclass` / `RemoveWindowSubclass` / `DefSubclassProc` / `GetWindowSubclass`) and a 69-byte `vba6.dll!EbMode` native x86 thunk. Callbacks are skipped safely when paused/stopped in the VB6 IDE, and slots detach automatically on `WM_NCDESTROY`.
- **IPAO Focus & Form Unload Safety:** All 23 `IOleInPlaceActiveObject` controls implement `UserControl_Hide` calling `DeActivateIPAO(Me)` and pass `Me` in `WM_KILLFOCUS`, preventing IDE/EXE teardown hangs and stale focus clearing across controls.
- **Unconditional Teardown & Handle Leak Prevention:** Every control's `Destroy*` routine runs unconditionally (never bailing early on `Handle = 0`), detaching all subclassed HWNDs, stopping timers, releasing `hIMC`, detaching collection shadow pointers (`FDetachAll`), and freeing cached GDI `HFONT`/`HBRUSH`/`HBITMAP`/`HTHEME` handles. `ReCreate*` preserves runtime `Tag` object references, selection, and buddy state.
- **Collection & Item Object Safety:** Collection classes (`CbrBands`, `ImcComboItems`, `ImlListImages`, `LlbLinks`, `Lvw*`, `SbrPanels`, `TbsTabs`, `TbrButtons`, `TbrButtonMenus`, `TvwNodes`) guard `ShadowObjectPointer <> 0`, validate before mutating native ComCtl state, roll back on failure, and expose `IsAttached`/`FDetach`/`FDetachAll`. Circular `Tag` assignments raise `Err 35700`, and detached object setters raise `Err 380`.
- **Win32 Message & UTF-16 Buffer Safety:** `WM_NOTIFY`, `WM_DRAWITEM`, `WM_MEASUREITEM`, and `WM_STYLECHANGED`/`WM_STYLECHANGING` handlers guard `If lParam = 0 Then Exit Function` before `CopyMemory`. Callback string writers (`LVN_GETDISPINFO`, `LVN_GETINFOTIP`, `TBN_GETINFOTIP`, `TVN_GETINFOTIP`, `TTN_GETDISPINFO`) validate `.cchTextMax` and write 2-byte UTF-16 NULs safely.
- **ListView Column Headers & Design Preview:** Added `PPListViewColumnHeaders.pag` for design-time column config, `PropertyBag` persistence, and live header rendering when `View = LvwViewReport`
- **Known MS Font Page Bug:** Microsoft's built-in `StandardFont` Property Page (`msstkprp.dll`) ignores Font Size edits on Apply -- change Font via the Properties Window (`F4`) `Font` (`...`) dialog instead
- **Automated Regression Test Suite (`TestBench`):** Includes `TestBench\TestBench.vbp` (compiling against only the 5-file core without `Common.bas`, `VisualStyles.bas`, or `CommonDialog.cls`), exercising all foundation modules and all 37 controls across 19 automated test suites (**1,835 checks passing, 0 failures** via `TestBench.exe /autorun`).

---

## Repository Structure

```text
VBCCR-Upgraded/
|-- Builds/                  37 control folders + shared 5-file core & optional CommonDialog
|-- Demo/                    ComCtlsDemo.vbp showcase app (see "New Controls" menu!)
|-- Common/                  Optional host-form VisualStyles / Common / Startup helpers
|-- OLEGuids/                OLEGuids.tlb and OLEGuids.odl source
|-- Resources/               Demo icons, AVI, and Resources.res
|-- TestBench/               19-suite automated regression test harness (TestBench.vbp)
|-- List of revisions.txt    Upstream revision history
`-- Readme.txt               OLEGuids.tlb setup note
```

---

## Quick Start (Adding Controls to a VB6 Std-EXE Project)

### 1. Register / Copy `OLEGuids.tlb` (IDE-Only)
1. Copy `OLEGuids\OLEGuids.tlb` into `C:\Windows\SysWOW64\` (64-bit Windows) or `C:\Windows\System32\` (32-bit Windows).
2. In the VB6 IDE: **Project -> References... -> Browse...** -> select `OLEGuids.tlb` and check **`OLE Guid and interface definitions`**.
   *(Only needed in the VB6 IDE; not distributed with your compiled `.exe`.)*

### 2. Add the 5-File Core
Add these files to your `.vbp` project:
- `OLEGuids.tlb` (Reference)
- `Builds\IWinSubclass.cls`
- `Builds\modSubclass.bas`
- `Builds\VTableHandle.bas`
- `Builds\ComCtlsBase.bas`

### 3. Add Your Desired Controls
For each control you want to use, add the `.ctl` (keeping its `.ctx` in the same folder), any `.cls` / `*Base.bas` helpers in that control's folder, and optionally the `.pag` files if you want `(Custom)` property pages in the IDE.

### Optional Modules
- **`Builds\CommonDialog.cls` + `Builds\CommonDialogBase.bas`:** Standalone File Open/Save, Color, Font, Print, PageSetup, BrowseForFolder, and Find/Replace dialogs. Not required by any control or property page.
- **`Common\VisualStyles.bas` + `Common\clsVisualStyleFix.cls`:** Host-form visual style / mnemonic focus fixes (`InitVisualStylesFixes`, `SetupVisualStylesFixes`) for intrinsic VB6 controls (like `Frame` or graphical `CommandButton`). Not required by `VBCCR-Upgraded` controls.

---

## All 37 Controls & Required Files

Add the **5-file core** above plus the files listed for each control:

| # | Control | Folder (`Builds\<Name>\`) | Files in Control Folder |
| --- | --- | --- | --- |
| 1 | `Animation` | `Builds\Animation\` | `Animation.ctl`, `PPAnimationGeneral.pag` |
| 2 | `CheckBoxW` | `Builds\CheckBoxW\` | `CheckBoxW.ctl` |
| 3 | `ComboBoxW` | `Builds\ComboBoxW\` | `ComboBoxW.ctl` |
| 4 | `CommandButtonW` | `Builds\CommandButtonW\` | `CommandButtonW.ctl` |
| 5 | `CommandLink` | `Builds\CommandLink\` | `CommandLink.ctl`, `PPCommandLinkGeneral.pag` |
| 6 | `CoolBar` | `Builds\CoolBar\` | `CoolBar.ctl`, `CbrBand.cls`, `CbrBandProperties.cls`, `CbrBands.cls`, `PPCoolBarBands.pag`, `PPCoolBarGeneral.pag` |
| 7 | `DTPicker` | `Builds\DTPicker\` | `DTPicker.ctl`, `PPDTPickerGeneral.pag` |
| 8 | `FontCombo` | `Builds\FontCombo\` | `FontCombo.ctl`, **`FontComboBase.bas`** |
| 9 | `FrameW` | `Builds\FrameW\` | `FrameW.ctl` |
| 10 | **`GDIPictureBox`** *(New)* | `Builds\GDIPicture\` | `GDIPictureBox.ctl`, `GDIPicture.cls`, **`GDIPictureBase.bas`**, `PPGDIPictureBoxGeneral.pag` |
| 11 | `HotKey` | `Builds\HotKey\` | `HotKey.ctl` |
| 12 | `ImageCombo` | `Builds\ImageCombo\` | `ImageCombo.ctl`, `ImcComboItem.cls`, `ImcComboItems.cls`, `PPImageComboGeneral.pag` |
| 13 | `ImageList` | `Builds\ImageList\` | `ImageList.ctl`, `ImlListImage.cls`, `ImlListImages.cls`, `PPImageListGeneral.pag`, `PPImageListImages.pag` |
| 14 | `IPAddress` | `Builds\IPAddress\` | `IPAddress.ctl`, `PPIPAddressGeneral.pag` |
| 15 | `LabelW` | `Builds\LabelW\` | `LabelW.ctl` |
| 16 | `LinkLabel` | `Builds\LinkLabel\` | `LinkLabel.ctl`, `LlbLink.cls`, `LlbLinks.cls`, `PPLinkLabelGeneral.pag` |
| 17 | `ListBoxW` | `Builds\ListBoxW\` | `ListBoxW.ctl` |
| 18 | `ListView` | `Builds\ListView\` | `ListView.ctl`, **`ListViewBase.bas`**, `LvwColumnHeader.cls`, `LvwColumnHeaders.cls`, `LvwGroup.cls`, `LvwGroups.cls`, `LvwListItem.cls`, `LvwListItems.cls`, `LvwListSubItem.cls`, `LvwListSubItems.cls`, `LvwVirtualListItem.cls`, `LvwVirtualListItems.cls`, `PPListViewColumnHeaders.pag`, `PPListViewGeneral.pag`, `PPListViewImageLists.pag`, `PPListViewSorting.pag` |
| 19 | `MCIWnd` | `Builds\MCIWnd\` | `MCIWnd.ctl` |
| 20 | `MonthView` | `Builds\MonthView\` | `MonthView.ctl`, `PPMonthViewGeneral.pag` |
| 21 | `OptionButtonW` | `Builds\OptionButtonW\` | `OptionButtonW.ctl` |
| 22 | `Pager` | `Builds\Pager\` | `Pager.ctl`, `PPPagerGeneral.pag` |
| 23 | `ProgressBar` | `Builds\ProgressBar\` | `ProgressBar.ctl`, `PPProgressBarGeneral.pag` |
| 24 | `RichTextBox` | `Builds\RichTextBox\` | `RichTextBox.ctl`, **`RichTextBoxBase.bas`**, `PPRichTextBoxGeneral.pag` |
| 25 | **`ScrollBar`** *(New)* | `Builds\ScrollBar\` | `ScrollBar.ctl`, `PPScrollBarGeneral.pag` |
| 26 | **`ScrollViewport`** *(New)* | `Builds\ScrollViewport\` | `ScrollViewport.ctl`, `PPScrollViewportGeneral.pag` |
| 27 | `Slider` | `Builds\Slider\` | `Slider.ctl`, `PPSliderAppearance.pag`, `PPSliderGeneral.pag` |
| 28 | `SpinBox` | `Builds\SpinBox\` | `SpinBox.ctl`, `PPSpinBoxGeneral.pag` |
| 29 | `StatusBar` | `Builds\StatusBar\` | `StatusBar.ctl`, `SbrPanel.cls`, `SbrPanelProperties.cls`, `SbrPanels.cls`, `PPStatusBarGeneral.pag`, `PPStatusBarPanels.pag` |
| 30 | `SysInfo` | `Builds\SysInfo\` | `SysInfo.ctl` |
| 31 | `TabStrip` | `Builds\TabStrip\` | `TabStrip.ctl`, `TbsTab.cls`, `TbsTabs.cls`, `PPTabStripGeneral.pag`, `PPTabStripTabs.pag` |
| 32 | `TextBoxW` | `Builds\TextBoxW\` | `TextBoxW.ctl`, `PPTextBoxWText.pag` |
| 33 | **`ToggleSwitch`** *(New)* | `Builds\ToggleSwitch\` | `ToggleSwitch.ctl`, `PPToggleSwitchGeneral.pag` |
| 34 | `ToolBar` | `Builds\ToolBar\` | `ToolBar.ctl`, `TbrButton.cls`, `TbrButtonMenu.cls`, `TbrButtonMenus.cls`, `TbrButtonProperties.cls`, `TbrButtons.cls`, `PPToolBarGeneral.pag`, `PPToolBarButtons.pag` |
| 35 | `TreeView` | `Builds\TreeView\` | `TreeView.ctl`, **`TreeViewBase.bas`**, `TvwNode.cls`, `TvwNodes.cls`, `PPTreeViewGeneral.pag` |
| 36 | `UpDown` | `Builds\UpDown\` | `UpDown.ctl`, `PPUpDownGeneral.pag` |
| 37 | `VirtualCombo` | `Builds\VirtualCombo\` | `VirtualCombo.ctl`, **`VirtualComboBase.bas`** |

---

## Running the Demo & Test Bench

- **Demo App:** Open [`Demo/ComCtlsDemo.vbp`](Demo/ComCtlsDemo.vbp) in VB6 (or compile with `VB6.EXE /make`). Check the **`New Controls`** menu in the main window to test **`ScrollBar`**, **`ScrollViewport`**, **`GDIPicture`**, and **`ToggleSwitch`**.
- **Test Bench:** Open [`TestBench/TestBench.vbp`](TestBench/TestBench.vbp) or run `TestBench.exe /autorun` to execute all 19 automated test suites and verify `TestBench\test_results.log`.

---

## License

Licensed under the [MIT License](LICENSE).
