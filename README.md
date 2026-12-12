# Metrology Workspace

A light-themed, local-first desktop file organizer for bubble drawings, datasheets, and project folders.

## Download
Open the [GitHub Actions builds](https://github.com/Owningturtle287/Metrology-test-repo/actions), select the latest successful **Build Windows desktop app** run, and download the `Metrology-Workspace-Windows` artifact. Extract the ZIP and run `Metrology Workspace.exe`. The executable is unsigned; Windows may display a SmartScreen warning.

## Development
Requires Python 3.12 with Tkinter. Run `python app.py`. Run storage tests with `python -m unittest discover -s tests -v`.

## File storage
Files are copied into the application's local data directory when imported; originals are not changed. Moving files changes their location in the workspace. Project folders accept any regular file; PowerPoint and Excel libraries accept only the corresponding filename extensions. Files open in the associated desktop application. No files are uploaded to GitHub or a cloud service. Back up the workspace directory to preserve your files and metadata.

## Editing on iPhone

[Open Part18 in Metrology Workspace](https://owningturtle287.github.io/Metrology-test-repo/?project=Part18) or choose **Projects → Part18** from the home-screen app. The first time you open the project, go online so the app can save the original drawing, editable PowerPoint and Excel datasheet together on this device. Reopening the project keeps your saved edits. Use the same browser or home-screen app to return to your copy.

For a new inspection, go to **Datasheets → Use template**, name the workbook and tap **Create copy**. Each new copy opens with wider columns A, B, D and E so the labels fit. The original template and your existing inspections are unchanged. Changes to a copy stay on your device.

Open an Excel workbook from **Datasheets** or a PowerPoint file from **Bubble Drawings** in the web app.

- **Delete a row or column** by tapping its number or letter, then the red delete button. Check the highlighted headers and the confirmation. Rows below move up and columns to the right move left.
- **Delete several** by tapping **Select** and then each header. Tap a selected header again to remove it from the selection. The confirmation lists the exact rows or columns. **Undo** restores the last deletion until you edit again, save, or switch worksheets.
- **Clear contents** under **Edit** removes values without moving cells. **Clear selection** only dismisses the selection.
- **Range** handles selection and merging. **Format** contains borders and alignment. **View** contains zoom and worksheet paging. Zoom magnifies the document without changing the layout or saved file. Tap the percentage to return to 100%.
- In presentations, **Slide** contains navigation and object actions. Select a text box and use **Text** to align text or insert a metrology symbol.

**Save** updates the workspace copy on this device. **Export** downloads a separate file. Excel recalculates formulas when you open the exported workbook. Protected sheets and some advanced workbook features, including linked tables, drawings and array formulas, can prevent structural edits.

Run the coordinate tests with `node --test tests/web_shift.cjs`. The Pages workflow also runs the mobile editor tests in Chromium and WebKit, then checks the exported workbook and slide XML.
