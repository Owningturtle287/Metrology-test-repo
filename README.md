# Metrology Workspace

A light-themed, local-first desktop file organizer for bubble drawings, datasheets, and project folders.

## Download
Open the [GitHub Actions builds](https://github.com/Owningturtle287/Metrology-test-repo/actions), select the latest successful **Build Windows desktop app** run, and download the `Metrology-Workspace-Windows` artifact. Extract the ZIP and run `Metrology Workspace.exe`. The executable is unsigned; Windows may display a SmartScreen warning.

## Development
Requires Python 3.12 with Tkinter. Run `python app.py`. Run storage tests with `python -m unittest discover -s tests -v`.

## File storage
Files are copied into the application's local data directory when imported; originals are not changed. Moving files changes their location in the workspace. Project folders accept any regular file; PowerPoint and Excel libraries accept only the corresponding filename extensions. Files open in the associated desktop application. No files are uploaded to GitHub or a cloud service. Back up the workspace directory to preserve your files and metadata.
