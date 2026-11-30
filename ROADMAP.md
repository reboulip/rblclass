# RBLclass roadmap

**Closed history** — Phases 0–7 and every shipped version (**v2.0.0.0**
through **v2.12.0.0**) — lives in
[docs/roadmap-history.md](docs/roadmap-history.md). This file holds **where we
are**, the **open carried-over items**, the next sprint milestone once one is
planned, and the **forward-looking phases**.

Reference docs from the legacy analysis:
[docs/legacy-overview.md](docs/legacy-overview.md),
[docs/legacy-reimplementation-roadmap.md](docs/legacy-reimplementation-roadmap.md),
[docs/parity-and-regression.md](docs/parity-and-regression.md).

## Where we are (2026-11-21)

The rewritten add-in reached full legacy parity as **v2.0.0.0**, went through
the pilot and general availability (Phases 6–7), and has since shipped
feedback waves up to **v2.12.0.0** (experimental re-encrypted filing of
protected mail, 2026-11-21 —
[release](https://github.com/reboulip/rblclass/releases/tag/v2.12.0.0)). All
of them are recorded in [history](docs/roadmap-history.md). The next sprint
milestone, **v2.13.0.0** (pane UI study and redesign, search depth, PDF
export, phishing warnings), was planned on 2026-11-21 from a `/gh-issues`
triage.

**v2.14.0.0** (store-level filing of encrypted mail, re-encryption fixes) was
planned on 2026-11-24 from the real-target feedback on [#62].

Open work: the v2.13.0.0 and v2.14.0.0 sprints below, plus the two real-target items,
encrypted (Stormshield) mail [#62] and the external-sender banner on
reply/forward [#46]. Phases 8–9 are forward-looking.

## Testing & validation strategy (applies to every item)

- **Automated unit tests:** all non-trivial logic lives in `RBLclass.Core`,
  covered by **xUnit + FluentAssertions + NSubstitute**. The folder-search
  matcher and the classify / send-guard decision logic are the highest-value
  surfaces. The Outlook adapter and add-in shell are excluded (they need a live
  Outlook) and validated manually.
- **Manual validation on this dev workstation:** every user-visible increment
  ships an installable add-in via the install kit; load into the dev Outlook
  and validate by hand before it moves on (`/reload-addin`).
- **Target validation:** parity-critical and COM/EDR/bitness-sensitive
  increments are re-checked on the real 32-bit target before pilot. Items that
  are explicitly **not verifiable on the dev machine** (Stormshield/S-MIME mail,
  the external banner) carry a re-verify note.

---

## Open carried-over items

Both items depend on mail this dev machine never receives (Stormshield/S-MIME,
the external-sender banner), so they are checked on the real 32-bit target and
stay out of sprint scope. The full specs and dev-side results are in the
archived version sections of [history](docs/roadmap-history.md).

- [ ] **Encrypted (Stormshield) mail: real-target verification** [#62].
      Covers v2.11.0.0 A3 (protected-mail guard and protection trace),
      v2.11.0.0 C2 (body images as removable attachments) and v2.12.0.0 A8
      (experimental re-encrypted filing). On a target workstation:
      **Target feedback 2026-11-23:** step 0 done (standard CMS envelope,
      RSA PKCS#1 v1.5 key transport); the standard path files protected mail
      decrypted; experimental re-encryption freezes then crashes Outlook.
      Both are addressed by **v2.14.0.0** (store-level filing A, re-encryption
      fixes B); re-run steps 2–6 on that version.
      1. ~~**Step 0, first:** inspect a real Stormshield mail's envelope.~~
         Done 2026-11-24 on a sample `.eml`: AES-256-CBC, RSA PKCS#1 v1.5,
         issuer + serial (see v2.14.0.0).
      2. **Standard path, card inserted**, Diagnostic logging on: classify one
         protected mail per path (move, copy, safety copy, keep a copy) with
         "remove attachments" on. The attachments must stay, and the log must
         show `protected mail detected by <Reason>` (expected:
         `StoredMessageClass`). A `Protected mail filed by … no longer reads
         as protected` warning means Outlook filed it decrypted (a known
         object-model limit). Read the class and flags from the
         `Protection trace` lines and decide whether `PR_SECURITY_FLAGS` or
         another class prefix should drive the check (today: class-based,
         flags logged only).
      3. **Card removed:** classify still files the mail; if nothing happens,
         send the `GetSelectedItems` warning line from the log.
      4. **Body images option on** (v2.11.0.0 C2): a protected mail with body
         images keeps its images and its body untouched.
      5. **Experimental re-encryption on** (Settings → Experimental): a
         classified Stormshield mail is filed re-encrypted (stored
         `IPM.Note.SMIME`) and opens decrypted in Outlook with all its parts;
         the external banner is stripped from the rebuilt body; with the card
         removed, the mail is filed through the standard path.
      6. **Regression pass on ordinary mail:** copy, safety copy, mark as read,
         attachment removal, conversation widening.
      Close #62 once 1–6 pass, or once the feature is shelved at step 0.

- [ ] **External-sender banner not stripped on reply/forward** [#46].
      v2.9.0.0 B1 applies the strip at draft creation (`Inspector.Activate`
      rather than `NewInspector`, plus `Explorer.InlineResponse` for inline
      replies), but it is **confirmed still broken on the real target
      (2026-07-28)**: detection works (Settings → "Diagnose selected mail"
      reports a match, and the filed-copy strip works), the reply/forward
      strip does not. v2.10.0.0 D1 added Settings → "Save diagnostic file",
      which writes the body with the matched banner highlighted to
      `%LocalAppData%\RBLclass\diagnostics\`. Next steps: on the target, check
      that action (file written, match highlighted, folder created on first
      use), get a diagnostic file for a reply/forward draft, root-cause why
      the strip fails there, then fix and re-verify on the target.

---

## v2.13.0.0 — feedback wave: pane UI study and redesign, search depth, PDF export, phishing warnings

Planned 2026-11-21 from the open GitHub issues (`/gh-issues` triage). Each
item embeds the implementation decisions made with the user — treat the item
text as the specification.

**Sprint order (user decision).** The sprint opens with the two studies,
**A1** and **D1**, and stops after them for user validation. Their validated
outcomes are then written into **A2** and **D3** (which are gated on them),
committed as a `ROADMAP.md` update, and only then implemented. B1, C1 and D2
do not depend on the studies and run in the waves after that validation.

### A — Pane UI

- [x] **A1.** Critical study of the whole pane UI, with #67 as its central
      constraint. Docs only: no code change in this item. Write
      `docs/ui-review.md` (internal doc, not the website) containing:
      1. **Inventory**: every element of `MainPaneView.xaml` (rows 0–7: the
         update and pinned-mail banners, the header icon buttons and index
         status dot, the query box, the results list with its per-row 👁/⤢
         buttons and three path display modes, the destination chips, the
         Options toggle and panel, Classify/Undo, the search feedback and
         journal), both layout modes (vertical, and the horizontal mode of
         v2.9.0.0 A2), and the modals (Settings, attachment disposition,
         Save-as picker, sent-item triage, name prompt, meeting hint).
      2. **The #67 problem, measured**: on new HP laptops (smaller screens)
         the pane cannot be narrowed without clipping. The header is a
         right-docked `DockPanel` (`LastChildFill="False"`), so the leftmost
         items (the `?` button, the index status dot) are pushed out of view,
         and the `Classement auto` text button takes a large share of the
         width. Widening the pane instead makes Outlook drop the mail list's
         column view. Measure the minimum pane width at which nothing is
         clipped today, in EN/FR/DE, and set a **target minimum width**
         (starting proposal: 260 DIP) at which everything stays usable.
      3. **Critique against named best practices**: Windows/Fluent design
         guidance on visual hierarchy, a single prominent primary action,
         progressive disclosure, icon-only buttons (tooltip plus accessible
         name, icon consistency), click-target size, spacing and alignment
         grid, text truncation, keyboard flow (v2.11.0.0 B3 `/` and focus
         return, B4 focus ring), and WCAG AA contrast (4.5:1) in light and
         dark themes. Each finding names the element, the guideline, and the
         impact.
      4. **Font scaling**: assess the issue's suggestion (font size
         proportional to the pane width) against responsive layout
         (wrapping, overflow menu, icon-only modes), and give a
         recommendation with its rationale.
      5. **At least two layout proposals**, each with mockups at the target
         minimum width and at a wide width (ASCII or embedded images),
         stating what moves, what is merged, and what is dropped.
      6. **A prioritized change list** (each change tagged quick win or
         structural) and a **proposed A2 specification**.

      Constraints the proposals must respect: CLAUDE.md "never resize the CTP
      after creation" ([[never-resize-ctp-after-creation]]); WPF on .NET
      Framework 4.8 with the hand-rolled MVVM and no new dependency; every
      string in EN/FR/DE. Validate the study with the user through
      `AskUserQuestion`, then rewrite A2 from the validated outcome and commit
      that `ROADMAP.md` change before A2 starts. [#67]

- [x] **A2.** Pane redesign: command bar with overflow, reflowing rows,
      three-column Top/Bottom layout (requires: A1). Files:
      - `Views/MainPaneView.xaml` and `.xaml.cs`;
      - `Views/Themes/Controls.xaml` and `Brushes.{Light,Dark}.xaml`;
      - `Resources/Strings{,.fr,.de}.resx`;
      - `RblClassTaskPaneHost.cs` (font mapping);
      - `RblClassAddIn.cs` (`ApplyDockSize` only, at creation);
      - `ViewModels/MainPaneViewModel.cs` (view-state properties only);
      - `Views/SentItemTriageWindow.xaml` and `SettingsWindow.xaml` (labels).

      No new dependency, no Core change.

      1. **Width contract.** At a view width of **200 DIP and above** (184 DIP
         column), no control is clipped and no label breaks mid-word, in
         EN/FR/DE, light and dark. Below 200 DIP, rows keep reflowing: no
         right-docked `DockPanel` chains anywhere in the pane. Set
         `d:DesignWidth="200"`.
      2. **Font and icons.** Set `FontFamily="Segoe UI" FontSize="12"` on the
         `MainPaneView` root. In `RblClassTaskPaneHost`, call
         `_elementHost.PropertyMap.Remove("Font")` right after creating the
         `ElementHost`. Secondary text (feedback, journal, banner subject) uses
         11 DIP and `MutedText`. Icons: `FontFamily="Segoe MDL2 Assets"`,
         `FontSize="16"`:

         | Command | Glyph |
         |---|---|
         | Save | `&#xE74E;` |
         | Attach | `&#xE723;` |
         | More | `&#xE712;` |
         | Refresh | `&#xE72C;` |
         | Settings | `&#xE713;` |
         | Help | `&#xE897;` |
         | Undo | `&#xE7A7;` |
         | Open folder (eye, keeps v2.9.0.0 A1) | `&#xE890;` |
         | Path display | `&#xE740;` |
         | Remove chip | `&#xE711;` |
         | Clear all | `&#xE8E6;` |
         | Chevrons | `&#xE76C;` / `&#xE70D;` |

         The easter-egg pig image is kept.
      3. **Command bar** (replaces `:88-144`). A `Grid` with columns `*, Auto,
         Auto, Auto`:
         - column 0: the Auto-class button, `HorizontalAlignment="Left"`,
           `Padding="8,4"`. Its label is `TextWrapping="WrapWithOverflow"` with no
           `MaxWidth`, and `AutomationProperties.Name` is
           `MainPane_AutoClass_Button`;
         - columns 1–3: Save as, Manage attachments and More, each 28×28 with
           `Margin="4,0,0,0"`, keeping their tooltips.

         More opens a `ContextMenu` (placement bottom, right-aligned) with Update
         folders, Settings…, Online documentation, a separator and a
         non-interactive line bound to `IndexStatusToolTip`. Each menu item calls
         the existing view-model method, then `ReturnFocusToSearch()`, exactly
         like today's click handlers. Declare children in visual order.
      4. **Search row.**
         - The existing `TextBox x:Name="QueryBox"` keeps every binding and
           handler, with `Padding="4,3,20,3"` and
           `AutomationProperties.Name=MainPane_QueryBox_Name`.
         - A placeholder `TextBlock` overlays it: `IsHitTestVisible="False"`,
           `MutedText`, trimmed, visible only while the box is empty.
         - An 8×8 status ellipse sits inside the box on the right
           (`Margin="0,0,8,0"`, same colour triggers, faint `Theme.Foreground`
           outline), with tooltip `IndexStatusToolTip` and name
           `MainPane_IndexStatus_Name`.
         - Under the box, a `MutedText` notice line shows `IndexStatusToolTip`
           only while the index is not ready, with
           `AutomationProperties.LiveSetting="Polite"`; raise
           `AutomationEvents.LiveRegionChanged` from its peer when the text
           changes. Add an `IsIndexReady` view-model property, raised with
           `IndexStatus`.
      5. **Results list.** Behaviour unchanged.
         - The item container style gets `AutomationProperties.Name="{Binding
           DisplayPath}"`; so does the row `CheckBox`.
         - Rows get `MinHeight="24"`.
         - The row buttons become 24×24 MDL2 icons with
           `MainPane_OpenFolder_Name` and `MainPane_ExpandPath_Name` (tooltips
           kept).
         - `v:PathTrim.RightReserve` matches the new button block.
      6. **Destinations.**
         - Remove the "Selected: N folders" header row (`:230-236`). Use
           `SelectionHeader` as the chips container's `AutomationProperties.Name`.
         - The chips container is a `Grid` with columns `*, Auto`: the chip
           `WrapPanel` in column 0, and a 24×24 clear-all icon (`&#xE8E6;`) in
           column 1, top-aligned, with the existing tooltip and name
           `MainPane_ClearAll_Name`.
         - Chip names get `MaxWidth="150"` and `TextTrimming="CharacterEllipsis"`
           (full-path tooltip kept).
         - The remove buttons are 20×20 with name
           `MainPane_RemoveDestination_ToolTip`.
      7. **Toggles row.** A `Grid` with columns `*, Auto`:
         - Options `ToggleButton` (`IsChecked` two-way to `IsOptionsExpanded`,
           `x:Name="OptionsToggle"`) on the left;
         - Journal `ToggleButton` (two-way to `IsStatusLogExpanded`, visible when
           `HasStatusEntries`, `x:Name="JournalToggle"`) on the right.

         Content is a chevron that turns via a trigger, plus `Pane_Options_Label`
         / `Pane_Journal_Label`. Add implicit `ToggleButton`, `ContextMenu`,
         `MenuItem` and `Separator` styles to `Controls.xaml`, using the theme
         brushes, with the checked state on `Theme.SelectionBackground` and the
         `Theme.FocusBorder` ring on `IsKeyboardFocused`, in both themes.
      8. **Options panel.** Each `CheckBox` gets `<TextBlock
         TextWrapping="Wrap" …/>` content. Keep `x:Name="FirstOptionCheckBox"`
         and the Tab-from-search behaviour.
      9. **Action row.** A `Grid` with columns `*, Auto`, a single instance for
         both modes:
         - Classify: `AccentButton`, stretched, `Padding="10,5"`, content a
           centred, wrapping `TextBlock` bound to `ClassifyButtonText`;
         - Undo: a 28×28 icon, `IsEnabled="{Binding CanUndo}"`, name
           `MainPane_Undo_Button`, tooltip `MainPane_Undo_ToolTip` with
           "(Ctrl+Z)" / "(Strg+Z)" appended.
      10. **Status.** The search feedback gets
          `AutomationProperties.LiveSetting="Polite"`, with `LiveRegionChanged`
          raised when `SearchFeedback` changes. The journal is unchanged.
      11. **Horizontal layout** (replaces v2.9.0.0 A2's bar).
          - `IsHorizontalLayout = ActualWidth >= 560 && ActualWidth >
            ActualHeight` (`MainPaneView.xaml.cs:32-35`).
          - When true, `DataTrigger` setters re-place the same elements into
            three columns: column 0 (`Width="300"`) holds the command bar, search,
            action row and status; column 1 (`Auto`, visible only while Options or
            Journal is open, in a vertical `ScrollViewer`) holds the Options panel
            and the journal; column 2 (`*`) holds the destinations above the
            results.
          - Delete the duplicated horizontal `StackPanel` (`:272-285`) and
            `CanShowJournalInVerticalMode`.
          - Check: at a 1200 × 163 DIP view, with one line of chips and Options
            open, at least 4 result rows (24 DIP each) are visible and nothing is
            clipped.
      12. **Contrast.**
          - Dark `Theme.AccentBackground` `#FF115EA3`, `AccentHover` `#FF0F548C`,
            `AccentPressed` `#FF0C3B5E`.
          - Update banner text `#FF201F1E` on `#FF8C00`.
          - A new `Theme.InputBorder` brush (light `#FF8A8886`, dark `#FFA19F9D`)
            for the `TextBox` and `ListBox` borders.
          - `SettingsWindow.xaml:100` and `:112` use `MutedText` instead of
            `#777`.
      13. **Banners and dialogs.**
          - The pinned-banner Delete button content wraps.
          - The Sent-items triage buttons get wrapping `TextBlock` content and
            the window gets `SizeToContent="Height"` (width 380, still not
            resizable).
      14. **Task-pane size (creation only).** `ApplyDockSize`, still called only
          from `EnsureTaskPane` before `Visible` and before the
          `DockPositionStateChange` subscription, sets:
          - Left/Right: `Width = Math.Max(360, ceil(229 × s) + 16)`;
          - Top/Bottom: `Height = Math.Max(300, ceil(207 × s))`;

          where `s = GetDpiForWindow(hwnd) / 96.0` and `hwnd` is the Outlook main
          window (`Process.GetCurrentProcess().MainWindowHandle`, as
          `DialogPlacement` uses; `GetDpiForWindow` requires Windows 10 1607,
          below the 1809 minimum). Log the requested size and `s`, and log the
          host's pixel size on its first `OnResize`. No size is ever set after
          creation.
      15. **Invariants (acceptance):**
          - the `/` jump;
          - focus return after every pane action, including the More menu items
            and the toggles;
          - Ctrl+Z, Enter / Ctrl+Enter, Ctrl tap, Tab to Options;
          - the focus ring on every focusable element in both themes;
          - a localized tooltip and `AutomationProperties.Name` on every
            icon-only button;
          - the CTP never resized after creation.
      16. **Strings.** Add these keys to all three resx files, remove
          `Pane_Options` and `Pane_Journal`, and keep `Status_SelectedFolders_*`
          (now an accessible name):

          | Key | EN | FR | DE |
          |---|---|---|---|
          | `MainPane_More_Name` | More actions | Plus d'actions | Weitere Aktionen |
          | `MainPane_More_ToolTip` | More: update folders, settings, online documentation | Plus : actualiser les dossiers, paramètres, documentation en ligne | Mehr: Ordner aktualisieren, Einstellungen, Online-Dokumentation |
          | `MainPane_UpdateFolders_MenuItem` | Update folders | Actualiser les dossiers | Ordner aktualisieren |
          | `MainPane_Settings_MenuItem` | Settings… | Paramètres… | Einstellungen… |
          | `MainPane_Help_MenuItem` | Online documentation | Documentation en ligne | Online-Dokumentation |
          | `MainPane_SaveAs_Name` | Save as .msg | Enregistrer en .msg | Als .msg speichern |
          | `MainPane_ManageAttachments_Name` | Manage attachments | Gérer les pièces jointes | Anlagen verwalten |
          | `MainPane_OpenFolder_Name` | Open folder | Ouvrir le dossier | Ordner öffnen |
          | `MainPane_ExpandPath_Name` | Change path display | Changer l'affichage du chemin | Pfadanzeige ändern |
          | `MainPane_ClearAll_Name` | Clear all destinations | Retirer toutes les destinations | Alle Ziele entfernen |
          | `MainPane_QueryBox_Name` | Search folders | Rechercher des dossiers | Ordner suchen |
          | `MainPane_QueryBox_Placeholder` | Search folders… | Rechercher un dossier… | Ordner suchen… |
          | `MainPane_IndexStatus_Name` | Folder index status | État de l'index des dossiers | Status des Ordnerindex |
          | `Pane_Options_Label` | Options | Options | Optionen |
          | `Pane_Journal_Label` | Journal | Journal | Journal |

          Also reword `IndexStatus_NotFound` to point at "⋯ > Update folders".
          This also fixes the EN wording "Refresh folders", which does not match
          the command's name.
      17. **Docs** (doc-keeper): update the walkthrough's "Pane icon buttons"
          section, the shortcuts note (Undo icon) and the pane-position note
          (sizes).
      18. **Verification.** A live check with the user at a 200 DIP view (about
          316 px of frame at 150 %) and at the default width, in EN/FR/DE, light
          and dark, docked Left/Right and Top/Bottom. Optionally run an offline
          layout check with the method in Appendix A of `docs/ui-review.md`.
      Validated by the user on 2026-11-21 (study: `docs/ui-review.md`): target
      200 DIP of view width, Proposal B, three-column Top/Bottom, Segoe UI 12 + MDL2
      icons, no font scaling. Acceptance criteria fixed earlier still apply. [#67]

### B — Folder search

- [x] **B1.** Add a maximum search depth for the folder search. New setting
      `MaxSearchDepth` (`SettingsKeys`, parsed in `Settings` like
      `MaxResults`): an integer, default **0 = unlimited**, negative values
      clamp to 0. It sits in Settings → Search as a numeric field labelled
      "Maximum search depth (0 = unlimited)", translated FR/DE.
      **Levels:** the store (PST) root is level 0 and its direct sub-folders
      are level 1. Compute a folder's depth from the `ParentEntryId` chain
      (keyed by `(StoreId, EntryId)`), **not** by splitting `FullPath`,
      because folder names may contain `/`. Cache depths alongside the
      normalized-path cache in `FolderSearchService` and rebuild them on the
      same `CacheVersion` change. Add `MaxDepth` to `FolderSearchOptions`
      (0 = unlimited) and wire it from the settings like `MaxResults`.
      **Behaviour (user decision: deeper folders are excluded):** a folder
      deeper than N is not a match candidate. It can still appear only
      through the existing collapse, as part of a matching ancestor of level
      ≤ N shown as `path | [...]`. With All results on, folders deeper than
      N are not listed either, and a listed level-N folder that has
      sub-folders gets the `FolderSearchResult.CollapsedSuffix` so the user
      can tell its subtree was cut. `MaxResults` applies after the depth
      filter. Favourite filesystem folders (`FavoriteFolderSearchAdapter`,
      flat) are not affected. xUnit cases: 0 means unlimited; a deep-only
      match is excluded; a matching ancestor at level ≤ N still collapses
      over its deep subtree; with All results on, a level-N folder with
      children carries the suffix; the store root is level 0; a folder name
      containing `/` gets the right depth; the cap counts results after
      depth filtering. Update the walkthrough settings table. [#68]

### C — Save as

- [ ] **C1.** Add PDF export to the pane's 💾 Save-as button (v2.8.0.0
      A1, today `.msg` only through `OutlookMailStore.SaveMailAsFile`).
      **Setting** `SaveAsFormat`: `Msg` (default), `Pdf`, `Ask`, in Settings
      next to the other save/attachment options, labelled "Outlook message
      (.msg)", "PDF (.pdf)", "Ask each time" (translated FR/DE). With `Ask`,
      the Save-as picker window shows a two-option format choice (`.msg`
      preselected) above its OK button; with `Msg` or `Pdf` the picker looks
      as it does today. The `.msg` path is unchanged.
      **PDF conversion** (no new dependency, no Word PIA reference):
      1. On the Outlook UI thread, per mail: `mail.SaveAs(<temp>.mht,
         olMHTML)` into `%TEMP%\RBLclass\pdf\` (random file name). MHTML
         carries the header block (From, Sent, To, Cc, Subject, Attachments),
         the body and inline images.
      2. On a **dedicated STA background thread** (Word runs out of process;
         Outlook OM calls stay on the UI thread): create one Word instance per
         batch through late binding (`Type.GetTypeFromProgID("Word.Application")`
         + `Activator.CreateInstance`, called via `dynamic` or
         `InvokeMember`), `Visible = false`, `DisplayAlerts = 0`; for each
         file `Documents.Open(path, ConfirmConversions: false, ReadOnly:
         true, AddToRecentFiles: false, Visible: false)`,
         `ExportAsFixedFormat(<dest>.pdf, 17 /* wdExportFormatPDF */)`,
         `Close(0)`; `Quit(0)` in a `finally`, and `Marshal.ReleaseComObject`
         on every Word object.
      3. Always delete the temp `.mht` files, even on failure.

      The pane shows its busy overlay with progress ("Saving as PDF… n/N").
      File name: the same sanitized subject as `.msg`, with `.pdf`; on a
      collision use `AttachmentFilenameCollisionResolver` (suffix). No
      checksum dedupe, since PDF bytes differ from one run to the next. If
      Word is missing or fails to start, write nothing and show a localized
      status "PDF export needs Microsoft Word". Only `MailItem`s are saved,
      as for `.msg`.
      **Encrypted mail (user decision: ask):** before converting, partition
      the batch with the shared protected-mail check (`ProtectedMailPolicy`).
      If any mail is protected, show one confirmation for the whole batch:
      "N of the selected mails are encrypted. The PDF will contain them
      unencrypted." with **Continue** and **Skip encrypted mails** (default:
      Skip). Skipped mails are reported in the pane journal with their own
      `_One`/`_Other` status keys, separate from failures.
      **Core:** the format resolution (setting plus the Ask choice), the PDF
      file naming and the protected/plain partition live in a small
      `RBLclass.Core` planner with xUnit tests.
      **Docs:** walkthrough settings table; `docs/security.md` and
      `website/docs/security.md` (plaintext PDF of encrypted mail only after
      explicit confirmation; out-of-process Word automation; temp MHTML
      cleaned up); tech-stack (Word late-bound, optional at runtime).
      Real-target check: Word automation is not blocked by the EDR on the
      32-bit target, and the confirmation appears for a Stormshield mail
      (not verifiable on the dev machine). [#69]
      - shipped, pending tests (not verifiable on the dev machine per the
        testing strategy; re-verify on the real target before pilot: Word
        automation is not blocked by the EDR on the 32-bit workstation, and the
        encrypted-mail confirmation appears for a real Stormshield mail. The
        dev-machine e2e passed: 2 mails to 2 PDFs, Ask picker with .msg
        preselected, skip and continue paths, temporary MHTML deleted.)

### D — Phishing warnings on external-banner mail

The goal (user decision): the user is warned **systematically, with no
action of their own**, when they open a link or an attachment from a mail
carrying the organization's external-sender banner, because a user who
already has a doubt does not need the tool. A warning before the link opens
is preferred; immediately after is acceptable if "before" is not feasible.
Applies to every item: a mail "carries the banner" when
`ExternalBannerStripper.ContainsBanner(htmlBody, <learned signature>)` is
true (signature: `SettingsKeys.ExternalBannerSignature`). The body is read
**only when the event fires**, never on each selection change (performance,
and reading a Stormshield body prompts for the smart card). No warning when
no signature has been learned. No global keyboard or mouse hook, no API
patching, no modification of the stored mail.

- [x] **D1.** Study: intercepting link clicks in banner mail. The Outlook
      object model has no hyperlink-click event, in either the reading pane
      or the inspector (the reason #37 was deferred on 2026-07-03).
      Prototype each candidate on the dev machine with throwaway code
      (not committed, or kept under `tools/` if useful later) and assess it
      on: before or after the open, whether it can cancel, whether the URL is
      known, coverage (reading pane, opened inspector, inline reply), EDR
      risk on the target, S/MIME impact, and performance. Candidates:
      1. **UI Automation** on the reading pane and inspector: hyperlink
         `Invoke` events, or `AutomationElement.FromPoint` at click time,
         from a UIA client on a background MTA thread inside Outlook's
         process (check for re-entrancy and deadlocks).
      2. A **thread-scoped** `WH_MOUSE` hook on Outlook's UI thread only
         (`SetWindowsHookEx` with that thread id, not a global hook) plus a
         UIA hit test of the element under the cursor to read the link's URL
         before Outlook follows it, and whether swallowing the click cancels
         the navigation.
      3. An out-of-context `SetWinEventHook(EVENT_SYSTEM_FOREGROUND,
         WINEVENT_OUTOFCONTEXT)` noticing a browser taking the foreground
         right after the user acted on a banner mail (after the fact, URL
         unknown, browser title available).
      4. **Rewriting links in the stored body** to a local handler (custom
         HKCU protocol): rejected a priori (modifies received mail, breaks
         S/MIME signatures, adds an executable and a trust boundary). Record
         why in the study.
      5. Word events on the inspector's `WordEditor` (`WindowSelectionChange`)
         and whether they reach Outlook-hosted Word at all.

      Deliverable: `docs/phishing-link-study.md` with the comparison matrix,
      the prototype findings, and a recommendation in this order of
      preference: before the open, otherwise after it, otherwise not
      feasible. Validate it with the user through `AskUserQuestion`, then
      rewrite D3 from the validated outcome and commit that `ROADMAP.md`
      change before D3 starts. [#37]

- [x] **D4.** Fix: the banner strip must never modify a received mail
      (found by D1, `docs/phishing-link-study.md` section 2.12). With *Strip
      banner from replies* on, `OnNewInspector` (`RblClassAddIn.cs`, ~754)
      subscribes `Inspector.Activate` for every inspector and its handler
      calls `_mailStore.StripBannerFromDraft(inspector.CurrentItem, sig)`.
      `StripBannerOnLiveMail` (`OutlookMailStore.cs`, ~1827-1851) rewrites
      `HTMLBody` and calls `Save()` without checking `mail.Sent`, so opening a
      received banner mail in its own window removes the banner from the
      stored mail for good (measured: body 1283 to 514 characters,
      `Sent=True`) and blinds D2/D3. Strip only drafts (`mail.Sent == false`),
      in `StripBannerFromDraft` itself so that every caller is covered; when
      the mail is sent, do nothing and log at Debug. Keep behaviour for
      reply/forward drafts unchanged. Add an adapter-level guard comment, and
      a Core-free test is not possible, so Claude verifies end to end: open a
      received fake banner mail (own window) with the setting on and check via
      COM that the stored body is unchanged and `Sent` is true, and that a
      reply draft is still stripped. No setting or string change. [#37]

- [ ] **D2.** Warn before an attachment from a banner mail opens. Hook the
      item events `BeforeAttachmentWriteToTempFile` and
      `BeforeAttachmentPreview` (both take `ref bool Cancel`) on (a) the
      single selected mail of the active explorer, re-hooked on the
      debounced `SelectionChange` (multi-selection or non-`MailItem`: no hook),
      and (b) each opened inspector's `CurrentItem` (hooked on
      `NewInspector`, released on `Inspector.Close`). Keep the item and
      event-source references in fields so the events keep firing, release
      the previous ones through `ComRef<T>` on every change, and unhook in
      `OnBeginShutdown`. Verify empirically and record in the item which
      events fire for double-click open, reading-pane preview and drag to the
      desktop. Saving an attachment (`BeforeAttachmentSave`) does not warn.
      When an event fires and the setting is on and the mail carries the
      banner, show a modal: title "Possible phishing", text "This attachment
      comes from an external email. It may be a phishing attempt.", the
      sender display name and real SMTP address (resolved as the existing
      external-recipient code does), the attachment file name, and buttons
      **Open anyway** / **Cancel** (Cancel is the default and `Esc`). Cancel
      sets `Cancel = true`. Top-level try/catch in each handler: on error,
      log and let the attachment open (fail open, as the send guard does).
      New setting `PhishingWarnAttachments`, default **on**, in Settings
      next to the external-banner options. **Core:** a
      `PhishingWarningPolicy` (setting, learned signature, HTML body →
      warn or not) and the message model, with xUnit tests. New strings in
      EN/FR/DE. Update the walkthrough and both `security.md` files. Dev
      verification: I run it end to end with a fake mail carrying a learned
      banner (UIA + COM, [[e2e-outlook-testing]]). Real banner mail is not
      verifiable on the dev machine: leave the checkbox open with
      `- shipped, pending tests` and re-verify on the real target. [#37]
      - shipped, pending tests (real banner / Stormshield mail, and the hook
        on an opened mail's own window, are not verifiable on the dev
        machine; re-verify both on the real target before pilot).
        **Recorded on the dev machine** (fake banner mail, reading pane): a
        click on the attachment fires `BeforeAttachmentWriteToTempFile` and
        then `BeforeAttachmentPreview`, both on the selected mail, and both
        carry the attachment. After "Open anyway" a 4 s grace period for the
        same mail avoids a second dialog for the follow-up event. Cancel
        leaves the reading pane on Outlook's "Loading…" state with its "Back
        to message" link. For an opened mail the item events are hooked on
        the first `Inspector.Activate` (at `NewInspector` the inspector's
        `CurrentItem` is not yet a `MailItem`); firing there could not be
        driven by synthetic input and stays to verify. Drag to the desktop
        was not tested.

- [ ] **D3.** Warn before a link from a banner mail opens (requires: D1,
      D4, and D2 for `PhishingWarningPolicy`/the warning window if D2 lands
      first; otherwise create them here). **Validated by the user on
      2026-11-21 from `docs/phishing-link-study.md`; section 5 of that study
      is the implementation spec and is authoritative (classes, hook
      procedures, hit test, sender resolution, strings table, Open-anyway
      logic, cleanup). Read it fully before implementing.** Summary of the
      validated decisions: warning **before** the open, systematic, banner
      mails only, URL known, cancellable; mechanism = two **thread-scoped**
      hooks on Outlook's UI thread (`WH_MOUSE` for clicks, `WH_GETMESSAGE`
      for Enter after Tab; never global, hMod NULL) plus repurposing the
      ribbon command `HyperlinkOpen` (`<commands>` block in `Ribbon.xml`,
      `.fr.xml`, `.de.xml`; callback `OnHyperlinkOpenRepurposed(IRibbonControl
      control, bool pressed, ref bool cancelDefault)` public on
      `RblClassAddIn`, exactly that three-argument signature or the menu item
      dies); the Word object model is reached by late binding through
      `AccessibleObjectFromWindow(OBJID_NATIVEOM)`, no Word interop; Ctrl+click
      in replies (own window and inline) is included; touch taps cannot be
      blocked (accepted gap, documented, no after-the-fact warning);
      banner detected from the **rendered text** at click time
      (`ExternalBannerStripper.ContainsBannerText`, tolerant to encodings),
      not from the HTML; no warning for `mailto:` or `#` anchors
      (`PhishingLinkFilter.IsWarnable`); fail-open everywhere; log only
      `scheme://host`, never the full URL; "Open anyway" re-follows through
      `Hyperlink.Follow()`. New setting `PhishingWarnLinks`, default **on**,
      in Settings next to the banner options; strings
      `PhishingLink_*` and `Settings_PhishingWarnLinks` in EN/FR/DE (table in
      study section 5.3); core types `ContainsBannerText`, `PhishingLinkFilter`,
      `PhishingWarningPolicy.ShouldWarnLink`, `LinkWarningMessage`, all
      xUnit-tested. Docs: walkthrough settings row, both `security.md` files
      (two thread-scoped hooks on Outlook's own thread, no injection, rendered
      text read at click time, no mail modified, host logged, touch gap),
      architecture hook rules. Dev verification: Claude runs the e2e cases of
      study section 5.14 (fake banner mail stored as UTF-8). **Not verifiable
      on the dev machine:** real banner/Stormshield mail, and above all the
      reaction of the corporate EDR to `SetWindowsHookEx` on the 32-bit
      target: leave the checkbox open with `- shipped, pending tests` and
      re-verify both on the real target before pilot. [#37]
      - shipped, pending tests (re-verify on the real target before pilot:
        real banner / Stormshield mail, and the EDR reaction to the two
        `SetWindowsHookEx` calls on the 32-bit workstation; also the cases not
        driven on the dev machine: an opened mail's own window, reply Ctrl+click
        in its own window and inline, image and table "button" links).
        **Verified on the dev machine** (fake banner mail, reading pane, real
        mouse and keyboard input): a click on a link, Enter on a selected link
        and the "Open hyperlink" context-menu item each show the warning with
        sender, full destination and the "Shown in the email as" line; Cancel
        opens nothing and "Open anyway" opens the browser; a mail without
        banner opens unchanged. The warning cannot be driven by touch taps
        (accepted gap).

---

## v2.14.0.0 — encrypted mail: store-level filing, re-encryption fixes

Planned 2026-11-24 from the real-target feedback on [#62] (log of 2026-11-23
and a sample Stormshield `.eml`). Version to be confirmed at sprint start.
Each item is the specification.

**What the target showed.**
1. **The standard path still leaks.** AutoClass moved a protected mail and
   logged `Protected mail filed by move no longer reads as protected … it was
   decrypted in memory when filed`. With the smart card inserted, Stormshield
   decrypts the opened item in memory, and `MailItem.Move` / `MailItem.Copy`
   persist that decrypted state: the filed mail is stored in clear in the
   destination.
2. **Experimental re-encryption freezes then crashes Outlook.** Three
   attempts, each: the two `IsEncryptedMail … detected by
   "StoredMessageClass"` lines (attachment gather, then
   `ClassifierService.SafeIsEncrypted`), then nothing until the next add-in
   start. No `Re-encrypted filing…` line (success or fallback) was written,
   so the hang is inside `TryReencrypt`, between `ReadDecryptedContent` and
   `VerifyEncryptedCopy`. Diagnostic logging was off, so the step is unknown.
3. **Envelope mismatch (step 0 of the carried-over item, done 2026-11-24).**
   The real Stormshield mail is an opaque `application/pkcs7-mime;
   smime-type=enveloped-data` (`smime.p7m`): content AES-256-CBC
   (`2.16.840.1.101.3.4.1.42`), key transport **RSA PKCS#1 v1.5**
   (`1.2.840.113549.1.1.1`), two `KeyTransRecipientInfo` addressed by
   issuer + serial (`FRAMATOME Encipherment CA`), no certificates in the
   envelope. `OutlookMailRebuilder.Encrypt` (`EnvelopedCms` on .NET Framework
   4.8) emits **RSA-OAEP** (`1.2.840.113549.1.1.7`), and the 4.8
   `CmsRecipient` has no padding overload. The suspected crash: once the copy
   is `IPM.Note.SMIME`, Stormshield / the smart-card middleware tries to
   decrypt an OAEP envelope it does not support.

**Strategy (user decision 2026-11-24).** A is the default behaviour for every
protected mail: it moves or copies the stored, still-encrypted message
without ever opening it through the Outlook object model, so nothing is
decrypted and nothing is re-encrypted. B keeps re-encryption as an
experimental, off-by-default feature and fixes what the target exposed.

**Target confirmation (2026-11-30, latest beta, reported on [#62]).** Encrypted mail is filed
unchanged, attachments included, by default. The experimental attachment removal and
re-encryption works. The feature stays experimental and off by default until it has had
more testing. The "pending tests" notes below date from before this confirmation.

### A — Store-level filing of protected mail (default)

- [x] **A1.** Add `MapiMessageMover` (internal, `RBLclass.Outlook.Adapter`):
      a store-level move/copy of one message through Extended MAPI
      `IMAPIFolder::CopyMessages`, the call Outlook itself makes on a
      drag-and-drop, which copies the stored message (its `IPM.Note.SMIME`
      class and its `smime.p7m` attachment byte for byte) without opening it.
      **API:** `bool TryTransfer(OutlookOM.Folder source, OutlookOM.Folder
      destination, string entryIdHex, bool move)`. Returns false on any
      failure, logged at `Warning` with the HRESULT (never throws).
      **Interop, no new dependency, no `[ComImport]` interface:** CLAUDE.md
      forbids hand-rolled `[ComImport]` declarations because every method
      of the interface gets an IL stub and one wrong signature crashes
      Outlook. There is no PIA for MAPI, so call the single method through
      its vtable slot instead:
      1. `object mapiObj = folder.MAPIOBJECT` (wrap the RCW and
         `Marshal.ReleaseComObject` it in `finally`);
         `IntPtr unk = Marshal.GetIUnknownForObject(mapiObj)`;
         `Marshal.QueryInterface(unk, ref IID_IMAPIFolder, out IntPtr folderPtr)`
         with `IID_IMAPIFolder = {0002030C-0000-0000-C000-000000000046}`.
         Same for the destination. `Marshal.Release` every pointer obtained,
         in `finally`.
      2. Slot index **20** of the `IMAPIFolder` vtable (IUnknown 0–2,
         IMAPIProp 3–13: GetLastError, SaveChanges, GetProps, GetPropList,
         OpenProperty, SetProps, DeleteProps, CopyTo, CopyProps,
         GetNamesFromIDs, GetIDsFromNames; IMAPIContainer 14–18:
         GetContentsTable, GetHierarchyTable, OpenEntry, SetSearchCriteria,
         GetSearchCriteria; IMAPIFolder 19 CreateMessage, **20
         CopyMessages**). Read it with
         `Marshal.ReadIntPtr(Marshal.ReadIntPtr(folderPtr), 20 * IntPtr.Size)`
         and bind it with `Marshal.GetDelegateForFunctionPointer` to
         `[UnmanagedFunctionPointer(CallingConvention.StdCall)] delegate int
         CopyMessagesFn(IntPtr self, IntPtr lpMsgList, IntPtr lpInterface,
         IntPtr lpDestFolder, IntPtr ulUIParam, IntPtr lpProgress, uint
         ulFlags)` (`ulUIParam` is a `ULONG_PTR`, hence `IntPtr`).
      3. `lpMsgList` points to an `ENTRYLIST { ULONG cValues; SBinary* lpbin }`
         holding one `SBinary { ULONG cb; LPBYTE lpb }`. Declare both as
         `[StructLayout(LayoutKind.Sequential)]` structs with a `uint` and an
         `IntPtr` field, so the 64-bit padding is right and the same binary
         works in 32-bit Outlook. Allocate the entry ID bytes (hex → bytes)
         and both structs with `Marshal.AllocHGlobal` and free them in
         `finally`. `lpInterface` = `IntPtr.Zero` (destination is an
         `IMAPIFolder`), `lpDestFolder` = the destination `folderPtr`,
         `ulUIParam` = `IntPtr.Zero`, `lpProgress` = `IntPtr.Zero`,
         `ulFlags` = `MESSAGE_MOVE` (`0x1`) for a move, `0` for a copy.
         `hr < 0` = failure; `MAPI_W_PARTIAL_COMPLETION` (`0x00040680`) is a
         failure too.
      UI thread only (STA), like every other adapter call.

- [x] **A2.** Route protected mail through A1 inside
      `OutlookMailStore.MoveItemToFolder` and `CopyItemToFolder` (requires:
      A1). Every caller is then covered without change: classify (move,
      copy, multi-destination, keep a copy, safety copy to Deleted Items),
      AutoClass, Undo (moves the filed item back), the delete path
      (`MoveItemToFolder(item, deletedItems)`), the sent-item triage, and the
      re-encryption fallback.
      **Flow** when the resolved item is a `MailItem` and
      `IsProtectedMail(mail, "StoreLevelFiling")` is true:
      1. Read the source folder (`mail.Parent` in a `ComRef`, its `EntryID`
         and `StoreID`), the entry ID, the Message-ID
         (`PR_INTERNET_MESSAGE_ID_W`) and the subject. Then **release the
         item** before the transfer: no OOM write may touch it, and
         `markAsRead` is ignored (it is already false for protected mail in
         `ClassifierService`).
      2. Snapshot the destination's matching rows: `Folder.GetTable` with
         the same filter as `MailItemProbes.ReadStoredProtectedClass`
         (protected class `LIKE 'IPM.Note.SMIME%' OR LIKE 'IPM.Note.Secure%'`,
         narrowed on Message-ID, else on subject), `EntryID` column only.
         A table never opens an item, so Stormshield is not triggered.
      3. `MapiMessageMover.TryTransfer(source, destination, entryId, move)`.
      4. Re-run the table and take the one `EntryID` not in the snapshot:
         that is the filed item, returned in the `MailItemRef`. The row
         matched the protected-class filter, so it is still stored
         encrypted. When no new row or more than one shows up, still return
         success with a `MailItemRef` whose `EntryId` is null; the classifier
         treats it like today's "EntryID could not be read" case (filed,
         not undoable, no history). Log that at `Warning`.
      5. On a transfer failure, **do not fall back** to `MailItem.Move/Copy`:
         that is the leak. Log `Warning` "Store-level filing failed (hr=…);
         the protected mail was left in place ({EntryId})" and throw, as
         today's failed-destination path does. The item counts as an error,
         stays where it was, and stays encrypted.
      Log `Information` "Protected mail filed at store level ({Move|Copy},
      {EntryId} -> {NewEntryId})". Ordinary mail and `MeetingItem` keep the
      current OOM path unchanged. The post-filing check in `ClassifierService`
      (`Protected mail filed by … no longer reads as protected`) stays as
      the safety net: after A2 it must no longer appear.
      **Verification on the dev machine:** import the sample Stormshield
      `.eml` (kept untracked outside git: it carries a real address) into a
      PST folder. With no key it stays stored `IPM.Note.SMIME`. Classify it
      by move, copy, keep a copy, two destinations and safety copy, then
      Undo, AutoClass and delete. Each time: the filed item is still
      `IPM.Note.SMIME` with its `smime.p7m`, the `Information` line is in the
      log, and Undo puts it back. Regression pass on ordinary mail.
      **Real target (pending tests, not verifiable here):** smart card
      inserted, Diagnostic logging on, classify a protected mail by every
      path. It must open decrypted from its new folder, the log must show
      `filed at store level`, and it must never show `no longer reads as
      protected`.
      **As implemented (2026-11-24).** The filed ref of a store-level filing is
      `MailItemRef.VerifiedProtected` (its row matched the protected filter),
      and the classifier skips the object-model post-check for it: in a PST
      the EntryID does not change on a move, and Outlook hands back the item
      it still holds (decrypted, stale parent), which made that check report
      a false loss. An unidentified new row gives `MailItemRef.Untracked`
      (filed, not undoable). The adapter remembers, for the session, the
      folder of every mail it filed at store level, so Undo and the safety
      copy do not read the source folder from that stale object. The deletes
      are routed too, since `MailItem.Delete` is an object-model move:
      `DeleteItem` moves a protected mail to Deleted Items at store level, and
      `DeleteItemPermanently` hard-deletes it in place through
      `IMAPIFolder::DeleteMessages` (vtable slot 21).
      **Verified on the dev machine:** Stormshield simulation (stored
      `IPM.Note.SMIME`, held decrypted in memory) and the real Stormshield
      `smime.p7m` envelope: move, keep a copy, two destinations, each followed
      by Undo. The filed rows stay `IPM.Note.SMIME` at identical size, Undo
      restores them, and Undo of a copy hard-deletes it (nothing left in
      Deleted Items). Ordinary mail regression (move + Undo, keep a copy +
      attachment removal) unchanged. - shipped, pending tests (not verifiable
      on the dev machine per the testing strategy above; re-verify on the
      real 32-bit target with the smart card inserted: every filing path keeps
      the mail encrypted and readable, and nothing crashes in 32-bit Outlook)

### B — Experimental re-encryption fixes

- [x] **B1.** Emit the envelope Stormshield uses: RSA PKCS#1 v1.5 key
      transport. Add `CmsEnvelopeBuilder` in `RBLclass.Core` (pure managed,
      netstandard2.0, no new dependency) and use it from
      `OutlookMailRebuilder.Encrypt` in place of `EnvelopedCms`.
      **Input:** the MIME entity bytes, the recipient's issuer name DER
      (`cert.IssuerName.RawData`), its serial number **big-endian**
      (`cert.GetSerialNumber()` is little-endian: reverse it in the adapter)
      and its RSA public key (`RSAParameters` from `cert.GetRSAPublicKey()`).
      **Output:** DER `ContentInfo { id-envelopedData (1.2.840.113549.1.7.3),
      [0] EXPLICIT EnvelopedData { version 0, recipientInfos SET {
      KeyTransRecipientInfo { version 0, IssuerAndSerialNumber,
      keyEncryptionAlgorithm rsaEncryption (1.2.840.113549.1.1.1) with NULL
      parameters, encryptedKey OCTET STRING } }, EncryptedContentInfo {
      id-data (1.2.840.113549.1.7.1), aes256-CBC (2.16.840.1.101.3.4.1.42)
      with the 16-byte IV as OCTET STRING parameters, [0] IMPLICIT encrypted
      content } } }`. The key is a random 32-byte AES key
      (`RandomNumberGenerator`), PKCS7 padding, encrypted with
      `RSA.Encrypt(key, RSAEncryptionPadding.Pkcs1)`. Zero the key and the IV
      buffers after use. A small private DER writer (definite lengths) is
      enough. Keep the adapter's self-check (decode the envelope, log the
      cipher and key transport at `Debug`), and log a `Warning` if the key
      transport is not `1.2.840.113549.1.1.1`.
      **Tests** (`CmsEnvelopeBuilderTests`): with a throwaway RSA key and a
      self-signed certificate (`CertificateRequest`), parse the output with
      `System.Formats.Asn1.AsnReader` (in the net8.0 shared framework, no
      package). Check the structure and OIDs above, the issuer and serial
      match, then decrypt the key with the private key (PKCS#1) and the
      content with AES-CBC, and get the input back. Two encryptions of the
      same input differ (random key and IV).
      **Verified on the dev machine (2026-11-24):** a re-encrypted filing with
      the self-signed test certificate logs `key transport
      1.2.840.113549.1.1.1`; the copy is stored `IPM.Note.SMIME` and Outlook
      opens it decrypted with both parts; the original goes to Deleted Items
      at store level, still encrypted. - shipped, pending tests (not verifiable
      on the dev machine per the testing strategy above; re-verify on the real
      target that Stormshield and the smart card open a re-encrypted copy)

- [x] **B2.** Step breadcrumbs so a crash on the target pinpoints the
      step. In `ClassifierService.TryReencrypt`, log at **`Information`**
      (not `Debug`: the target runs without diagnostic logging) "Re-encrypted
      filing step {Step} ({EntryId})" before each step: `eligibility`,
      `certificate`, `read`, `build`, `encrypt`, `create` (once per
      destination), `verify`, `original`. Inside
      `OutlookMailRebuilder.CreateEncryptedCopy`, log the same way before
      `stub`, `reopen`, `payload-check`, `envelope`, `class-switch` (the
      `MessageClass = "IPM.Note.SMIME"` + `Save`) and after the final save.
      No subject, body, address or file name, as today. The Serilog file
      sink is not buffered, so the last line written before a crash
      survives.

- [x] **B3.** Re-encrypt only when it buys something (requires: A2). With
      A2, the standard path keeps a protected mail encrypted, so rebuilding
      it is only needed to change its content. In `ClassifierService`, call
      `TryReencrypt` only when `ReencryptProtected` is on **and** the request
      changes the content of this item: `RemoveAttachments`, at least one
      attachment-disposition row for this item, or `StripBanner`. Otherwise
      the item takes the standard path (store-level filing, A2) without
      opening the rebuilder. Update the Experimental setting's description
      (EN/FR/DE resx) to say it applies when attachments are removed or the
      banner is stripped from an encrypted mail. Unit tests in
      `ClassifierServiceReencryptTests`: with re-encryption on, a plain
      classify of a protected mail never calls `IMailRebuilder`; with
      "remove attachments", it does.
      **Real target (pending tests):** card inserted, Diagnostic logging on,
      "remove attachments" on a protected mail. Expected: filed
      re-encrypted, it opens decrypted without its attachments, and no
      freeze. If it still freezes, send the last `step` line from the log.
      **As implemented:** a disposition row counts only when its action is not
      `Keep`; the banner counts when a banner signature is set.
      **Verified on the dev machine (2026-11-24, re-encryption on):** a plain
      classify of a protected mail is filed at store level with no
      re-encryption step in the log; with "remove attachments" the mail is
      re-encrypted (copy `IPM.Note.SMIME`, no attachments, opens decrypted)
      and the original goes to Deleted Items at store level, still encrypted.
      The new Experimental description renders in the Settings window.
      - shipped, pending tests (not verifiable on the dev machine per the
      testing strategy above; re-verify the real-target case above)

- [x] **B4.** Create the re-encrypted copy without ever reading its payload
      back (2.14.0.1, beta2; requires: B3). **Target result of 2026-11-24
      (beta1):** five re-encrypted filings with "remove attachments" all
      stopped at `Re-encryption step payload-check`, ~0.95 s later logged
      `the stored payload does not match`, fell back (`CopyFailed`) and filed
      the original at store level: its `smime.p7m` was byte-identical to the
      source, so the attachment stayed, while the "Save to" files (written
      before the build) were on disk. No freeze. Probable cause: the check
      re-opened the `IPM.Note` stub that carried the ciphertext and read its
      `smime.p7m` through the object model, and Stormshield decrypted it in
      memory (the second spent each time matches a smart-card operation). The
      failed stub was then removed with `MailItem.Delete`, an object-model
      move to the PST's Deleted Items that can write the in-memory decrypted
      state (#62).
      **Change** in `OutlookMailRebuilder.CreateEncryptedCopy`:
      1. `CreateStub` (PostItem stage) no longer attaches anything: subject
         and delivery time, save, class `IPM.Note`, save.
      2. Re-open as `MailItem`, add the recipients and envelope, save; then
         `AttachPayload` (the ciphertext as `smime.p7m`,
         `application/pkcs7-mime`), class `IPM.Note.SMIME`, save. The item is
         never re-opened while it carries the payload and the payload is
         never read. Breadcrumbs: `stub`, `reopen`, `envelope`, `attach`,
         `class-switch`, `saved`, `stored-check`.
      3. `stored-check` replaces `payload-check`: the destination's contents
         table (narrowed on the copied Message-ID, else the subject, any
         class; `MailItemProbes.ReadStoredRow`) must show the copy's row with
         class exactly `IPM.Note.SMIME`, `PR_HASATTACH` true and
         `PR_MESSAGE_SIZE` at least the payload length. The rule is
         `EncryptedCopyCheck.Evaluate` in Core (`EncryptedCopyCheckTests`);
         an unreadable column is not a failure. A failure logs `Warning` with
         the failing check, class, flag, size and payload length.
      4. An incomplete copy is hard-deleted at store level
         (`MapiMessageMover.TryDelete`, `IMAPIFolder::DeleteMessages`), never
         with `MailItem.Delete`, after the add-in's reference is released.
      5. `VerifyEncryptedCopy` runs the same table check for a copy this
         instance created (session map of folder, Message-ID, subject and
         payload length) and no longer opens the copy.
      **Verified on the dev machine (2026-11-25, self-signed certificate,
      Stormshield simulation, "remove attachments" with two attachments):**
      every step logged through `stored-check` (stored size 10914 B for a
      972 B payload), `1 destination(s), 0 part(s)`; the copy is stored
      `IPM.Note.SMIME` with an attachment and opens decrypted with its body
      and sender and no attachment; the original went to Deleted Items at
      store level, still `IPM.Note.SMIME`. - shipped, pending tests (not
      verifiable on the dev machine per the testing strategy above; on the
      target, card inserted, "remove attachments" with "Save to": the filed
      copy opens decrypted without its attachments, the log shows
      `stored-check` then `Re-encrypted filing: 1 destination(s)`, and no
      stub is left in the PST's Deleted Items)

### C — Packaging

- [x] **C1.** Every RBLclass DLL carries the product version (2.14.0.2,
      beta3). **Target result of 2026-11-27 (beta2):** the add-in started as
      `version 2.14.0.1` but logged `Re-encryption step payload-check` and
      `the stored payload does not match`, which exist only in the code
      before B4. The published beta2 kit and MSI both contain B4, so B4
      never ran there. `RBLclass.Core` and `RBLclass.Outlook.Adapter` had
      been pinned at 2.4.0.0 since v2.4.0.0, so beta1 and beta2 shipped them
      with the same file version, and the MSI kept the installed beta1 copies
      while it replaced the add-in shell (2.14.0.0 → 2.14.0.1). The kit is
      not affected: it deletes `AddIn\` before copying.
      **Change:**
      1. `RBLclass.Core.csproj` and `RBLclass.Outlook.Adapter.csproj` set
         `Version`, `AssemblyVersion` and `FileVersion` to the product
         version, bumped with `AssemblyInfo.cs` and `release.config.json`
         (CLAUDE.md "Sprint start: version stamp").
      2. `VersionParityTests` (Core.Tests) fails when `AssemblyInfo.cs`, either
         csproj or the built Core assembly differs from
         `release.config.json`'s `AssemblyVersion`.
      3. `Stage-ProductRelease.ps1` step 4 refuses to package when any
         `RBLclass.*.dll` in the payload (satellites included) has a file or
         assembly version other than the release version. Run against the
         beta2 payload, it rejects Core and Adapter.
      4. The startup line logs `core {CoreVersion}, adapter {AdapterVersion}`
         and a `Warning` when they differ from the add-in version.
      **Verified on the dev machine (2026-11-28):** the build output carries
      2.14.0.1 on all five RBLclass DLLs, and the startup line reads
      `version 2.14.0.1, 64-bit process=true, core 2.14.0.1, adapter
      2.14.0.1`. On the target, check the startup line after installing
      beta3 over beta2 with the MSI: core and adapter must read 2.14.0.2.

---

## Phase 8 — Continuous maintenance (ongoing)

- [ ] Regression test plan executed on every Semi-Annual Enterprise channel
      update (typically January and July). Matrix: install, folder indexing,
      folder search, open-folder, classify (single + multi-destination),
      conversation widening, sub-folder creation, attachment removal, send-time
      guards, sent-item triage, settings persistence — mirrors the parity
      checklist in [docs/legacy-overview.md](docs/legacy-overview.md) §9.
- [ ] Watch the Microsoft 365 roadmap / deprecation notices for COM add-ins
      and classic Outlook.
- [ ] Annual review of the migration plan toward "new Outlook" if/when that
      becomes a corporate direction.

## Phase 9 — Security hardening (audit 2026-06-07)

A full audit found **no critical or high-severity vulnerabilities** (SQL fully
parameterized, no path traversal, no hardcoded secrets, no crypto, no outbound
network calls, COM lifetime managed via `ComRef<T>`). The items below are
**defense-in-depth and enterprise due-diligence** for a corporate security
review — several will be dropped on risk/benefit for a per-user, no-network,
single-machine add-in, but are recorded so the review trail is explicit.
Since the audit, the posture gained an opt-in update check (v2.7.0.0) and
in-box S/MIME encryption for the experimental re-encrypted filing
(v2.12.0.0); `docs/security.md` is the current reference. Completed items
are archived in [history](docs/roadmap-history.md).

### Evidence & process (highest value for sign-off)
- [ ] **Authenticode-sign the DLL + MSI** with the internal-PKI Code Signing
      cert (OID 1.3.6.1.5.5.7.3.3), timestamped — promoting today's optional
      signing to the GA default.
- [ ] **Dependency vulnerability scanning** in CI
      (`dotnet list package --vulnerable --include-transitive` + Dependabot over
      `SQLitePCLRaw`, `Microsoft.Data.Sqlite`, `Serilog`). Pin and re-verify on
      every bump — the COM host has no binding redirects
      ([[com-addin-no-binding-redirects]]).
- [ ] **SAST in CI** (Roslyn security analyzers / CodeQL, security rules as
      build errors), added to the existing `.github/workflows/ci.yml`, which
      only runs the Core tests today.
- [ ] **SBOM** per release artifact.

### Error handling & data leakage (actionable code changes)
- [ ] **Stop showing raw exception text to users.** `ShowError`
      (`RblClassAddIn.cs`) calls `MessageBox.Show(ex.ToString())`. Show a
      friendly message instead; the full exception is already logged
      (v2.7.1.0 D3).
- [ ] **Replace silent `catch { }` blocks** in `OutlookMailStore.cs` (16 left
      on 2026-11-21) with logged catches (notably the attachment-strip swallow —
      a filed copy could silently retain attachments the user believes were
      removed, [[classify-attachments-on-copy]]; surface that failure to the
      user).
- [ ] **Decide & document send-guard failure behavior.** `Application_ItemSend`
      deliberately **fails open** (CLAUDE.md forbids exceptions escaping into
      Outlook). A security team may want the external-recipient guard to **fail
      safe**. Narrow the catch so a guard *evaluation* error still prompts while
      genuine COM faults stay contained; document the stance.
### Policy & tamper resistance
- [ ] **Admin-lockable security settings.** The security-relevant toggles
      (`SendExternalWarning`, `InternalDomains`, `ForgottenAttachmentKeywords`)
      live in the user-writable SQLite `Settings` table. Add an optional **HKLM
      policy override** the security team can push by GPO (admin policy wins).
      *Likely the highest-value enterprise-specific item.*

### Input validation (low risk)
- [ ] **Cap free-text inputs:** length-limit the folder-search query and the
      settings text editors; add an **upper** bound to `MaxResults`
      (`Settings.ParseMaxResults` clamps only the lower bound today).
- [ ] **Validate `InternalDomains` format** (reject entries without a
      `domain.tld` shape).

### Minor / best-practice
- [ ] **Use `SqliteConnectionStringBuilder`** instead of `"Data Source=" +
      _dbPath`.
- [ ] **Drop file/DB paths from user-facing dialogs** unless in an explicit
      diagnostics mode.

### Accepted by design (recorded so they are not re-flagged)
- **Plaintext SQLite settings/folder index** — contents are non-secret;
  confidentiality relies on the per-user `%LocalAppData%` ACL (the correct OS
  trust boundary). No app-level encryption planned.
- **External-recipient and diagnostics dialogs** that display addresses/paths
  are **intentional UX**, not information-disclosure leaks.
