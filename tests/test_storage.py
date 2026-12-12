import unittest
from tempfile import TemporaryDirectory
from pathlib import Path
from storage import Workspace, kind

class StorageTest(unittest.TestCase):
    def setUp(self):
        self.tmp=TemporaryDirectory()
        self.root=Path(self.tmp.name)
        self.ws=Workspace(self.root/"workspace")
        self.folder=self.ws.folders()[0]["id"]
    def tearDown(self):
        self.ws.close()
        self.tmp.cleanup()
    def source(self,name):
        p=self.root/name
        p.write_bytes(b"sample")
        return p
    def test_types(self):
        self.assertEqual(kind("A.PPTX"),"bubble")
        self.assertEqual(kind("B.XLSM"),"data")
        self.assertEqual(kind("a.csv"),"other")
        for name,tab in [("A.xlsx","bubble"),("B.pptx","data"),("C.pdf","data")]:
            with self.assertRaises(ValueError): self.ws.import_file(self.source(name),tab)
    def test_move_and_persist(self):
        p=self.source("drawing.pptx")
        ident=self.ws.import_file(p,"bubble")
        self.assertEqual(self.ws.path(ident).read_bytes(),b"sample")
        self.ws.move(ident,"projects",self.folder)
        self.assertEqual(len(self.ws.files("bubble")),0)
        self.assertEqual(len(self.ws.files("projects",self.folder)),1)
        with self.assertRaises(ValueError): self.ws.move(ident,"data")
        self.ws.close()
        self.ws=Workspace(self.root/"workspace")
        self.assertEqual(self.ws.get(ident)["folder"],self.folder)
        self.ws.move(ident,"bubble")
        self.assertTrue(p.exists())
    def test_projects_and_remove(self):
        folder=self.ws.add_folder("Inspection 1")
        with self.assertRaises(ValueError): self.ws.add_folder("inspection 1")
        ident=self.ws.import_file(self.source("report.pdf"),"projects",folder)
        with self.assertRaises(ValueError): self.ws.delete_folder(folder)
        self.ws.rename_folder(folder,"Inspection 2")
        self.ws.remove(ident)
        self.assertTrue((self.ws.root/"Removed"/ident/"report.pdf").exists())
        self.ws.delete_folder(folder)
    def test_duplicate_names(self):
        p=self.source("test.xlsx")
        a=self.ws.import_file(p,"data")
        b=self.ws.import_file(p,"data")
        self.assertNotEqual(a,b)
        self.assertTrue(self.ws.path(a).exists())
        self.assertTrue(self.ws.path(b).exists())

if __name__=="__main__": unittest.main()
