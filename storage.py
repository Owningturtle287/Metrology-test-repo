"""Local workspace storage; no network calls."""
from pathlib import Path
import sqlite3
import shutil
import uuid
from datetime import datetime, timezone

PPT = {".ppt", ".pptx", ".pptm", ".pps", ".ppsx", ".ppsm", ".pot", ".potx", ".potm"}
XLS = {".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt", ".xltx", ".xltm", ".xlam", ".xla"}
LIBRARIES = {"bubble": "Bubble Drawings", "data": "Datasheets"}

def kind(name):
    suffix = Path(name).suffix.lower()
    return "bubble" if suffix in PPT else "data" if suffix in XLS else "other"

class Workspace:
    def __init__(self, root):
        self.root = Path(root)
        self.root.mkdir(parents=True, exist_ok=True)
        self.objects = self.root / "files"
        self.objects.mkdir(exist_ok=True)
        self.db = sqlite3.connect(self.root / "workspace.sqlite3")
        self.db.row_factory = sqlite3.Row
        self.db.execute("PRAGMA foreign_keys=ON")
        with self.db:
            self.db.executescript("""
                CREATE TABLE IF NOT EXISTS folders (
                    id TEXT PRIMARY KEY, name TEXT NOT NULL COLLATE NOCASE UNIQUE);
                CREATE TABLE IF NOT EXISTS files (
                    id TEXT PRIMARY KEY, name TEXT NOT NULL, size INTEGER NOT NULL,
                    added TEXT NOT NULL, location TEXT NOT NULL, folder TEXT REFERENCES folders(id),
                    CHECK ((location='projects' AND folder IS NOT NULL) OR
                           (location IN ('bubble','data') AND folder IS NULL)));
                CREATE TABLE IF NOT EXISTS settings (key TEXT PRIMARY KEY, value TEXT);
            """)
            if not self.db.execute("SELECT 1 FROM settings WHERE key='initialized'").fetchone():
                self.db.execute("INSERT INTO folders VALUES (?,?)", (uuid.uuid4().hex, "General Project"))
                self.db.execute("INSERT INTO settings VALUES ('initialized','1')")

    def close(self):
        self.db.close()

    def folders(self):
        return self.db.execute("""SELECT folders.*, COUNT(files.id) AS count FROM folders
          LEFT JOIN files ON files.folder=folders.id GROUP BY folders.id ORDER BY folders.name COLLATE NOCASE""").fetchall()

    def add_folder(self, name):
        name = name.strip()
        if not name or len(name) > 100:
            raise ValueError("Enter a folder name of 1–100 characters.")
        ident = uuid.uuid4().hex
        try:
            with self.db:
                self.db.execute("INSERT INTO folders VALUES (?,?)", (ident, name))
        except sqlite3.IntegrityError:
            raise ValueError("A project folder with that name already exists.") from None
        return ident

    def rename_folder(self, ident, name):
        name = name.strip()
        if not name or len(name) > 100:
            raise ValueError("Enter a folder name of 1–100 characters.")
        try:
            with self.db:
                self.db.execute("UPDATE folders SET name=? WHERE id=?", (name, ident))
        except sqlite3.IntegrityError:
            raise ValueError("That folder name is already in use.") from None

    def delete_folder(self, ident):
        if self.db.execute("SELECT 1 FROM files WHERE folder=?", (ident,)).fetchone():
            raise ValueError("Move or remove the files in this folder first.")
        with self.db:
            self.db.execute("DELETE FROM folders WHERE id=?", (ident,))

    def validate(self, name, location, folder=None):
        if location in LIBRARIES:
            if kind(name) != location:
                raise ValueError(LIBRARIES[location] + " only accepts " +
                                 ("PowerPoint" if location == "bubble" else "Excel") + " files.")
            if folder is not None:
                raise ValueError("A library file cannot have a project folder.")
        elif location == "projects":
            if not self.db.execute("SELECT 1 FROM folders WHERE id=?", (folder,)).fetchone():
                raise ValueError("Choose an existing project folder.")
        else:
            raise ValueError("Unknown destination.")

    def import_file(self, source, location, folder=None):
        source = Path(source)
        if not source.is_file():
            raise ValueError("Select a regular file.")
        self.validate(source.name, location, folder)
        ident = uuid.uuid4().hex
        dest = self.objects / ident
        dest.mkdir()
        try:
            copied = dest / source.name
            shutil.copy2(source, copied)
            with self.db:
                self.db.execute("INSERT INTO files VALUES (?,?,?,?,?,?)",
                    (ident, source.name, copied.stat().st_size,
                     datetime.now(timezone.utc).isoformat(), location, folder))
        except BaseException:
            shutil.rmtree(dest, ignore_errors=True)
            raise
        return ident

    def files(self, location, folder=None):
        return self.db.execute("SELECT * FROM files WHERE location=? AND folder IS ? ORDER BY added DESC",
                               (location, folder)).fetchall()

    def get(self, ident):
        row = self.db.execute("SELECT * FROM files WHERE id=?", (ident,)).fetchone()
        if not row:
            raise ValueError("This file no longer exists in the workspace.")
        return row

    def path(self, ident):
        row = self.get(ident)
        return self.objects / row["id"] / row["name"]

    def move(self, ident, location, folder=None):
        row = self.get(ident)
        self.validate(row["name"], location, folder)
        with self.db:
            self.db.execute("UPDATE files SET location=?, folder=? WHERE id=?", (location, folder, ident))

    def remove(self, ident):
        path = self.path(ident)
        # Keep a recoverable copy in a local Removed folder instead of permanent deletion.
        trash = self.root / "Removed"
        trash.mkdir(exist_ok=True)
        target = trash / ident
        path.parent.rename(target)
        try:
            with self.db:
                self.db.execute("DELETE FROM files WHERE id=?", (ident,))
        except BaseException:
            target.rename(path.parent)
            raise
