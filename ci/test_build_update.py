import json
import tempfile
import unittest
from pathlib import Path
import zipfile
from build_update import build, digest, restore_baseline

A, B = "a"*40, "b"*40
ROOT = "Office Tools/"
def make(path, version, head, payload, extra=None):
    files = {ROOT+"BUILD-MANIFEST.json":json.dumps({"bundle":version,"components":[{"repo":"office-tools-platform","head":head}]}).encode(),
             **{ROOT+k:v for k,v in payload.items()}}
    for prefix in (ROOT,""):
        files[prefix+"SHA256SUMS.txt"]="\n".join(digest(v)+"  "+k[len(prefix):] for k,v in sorted(files.items()) if k.startswith(prefix)).encode()
    if extra: files.update(extra)
    with zipfile.ZipFile(path,"w") as z:
        for k,v in files.items(): z.writestr(k,v)
    return digest(path.read_bytes())
class UpdateChecks(unittest.TestCase):
    def setUp(self):
        self.temp=tempfile.TemporaryDirectory()
        self.root=Path(self.temp.name)
        self.old,self.new,self.out=(self.root/p for p in ["base.zip","target.zip","update.zip"])
        self.args=dict(base_version="0.1.2-beta012",target_version="0.1.2-beta013",base_head=A,target_head=B)
        self.args["base_sha"]=make(self.old,self.args["base_version"],A,{"Apps/a":b"old","Apps/same":b"same","Apps/obsolete":b"old"})
        self.args["target_sha"]=make(self.new,self.args["target_version"],B,{"Apps/a":b"new","Apps/same":b"same","Apps/new":b"added"})
    def tearDown(self):
        self.temp.cleanup()
    def test_exact_delta(self):
        m=build(self.old,self.new,self.out,**self.args)
        paths={x["path"] for x in m["changed_files"]}
        self.assertIn(ROOT+"Apps/a",paths)
        self.assertIn(ROOT+"Apps/new",paths)
        self.assertNotIn(ROOT+"Apps/same",paths)
        self.assertEqual([x["path"] for x in m["removed_vendor_files"]],[ROOT+"Apps/obsolete"])
        with self.assertRaises(ValueError): build(self.old,self.new,self.out,**self.args)
    def test_wrong_base_or_channel(self):
        for changes in ({"base_sha":"0"*64},{"base_head":"x"*40},{"base_version":"0.1.2"},{"base_version":"0.1.2-beta011"}):
            with self.subTest(changes=changes):
                with self.assertRaises(ValueError): build(self.old,self.new,self.out,**(self.args|changes))
    def test_corruption_and_unsafe_paths(self):
        for path in ("../escape",ROOT+"Config/settings.json",ROOT+"Apps/../bad",ROOT+"Apps/SAME"):
            self.new.unlink()
            self.args["target_sha"]=make(self.new,self.args["target_version"],B,{"Apps/same":b"same"},{path:b"bad"})
            with self.subTest(path=path):
                with self.assertRaises(ValueError): build(self.old,self.new,self.out,**self.args)
    def test_immutable_baseline_parts(self):
        directory=self.root/"baseline"
        directory.mkdir()
        data=self.old.read_bytes()
        records=[]
        for i,raw in enumerate((data[:100],data[100:])):
            path=directory/f"previous-portable.part{i:02d}"
            path.write_bytes(raw)
            records.append({"path":str(path.relative_to(self.root).as_posix()),"sha256":digest(raw)})
        reconstructed=self.root/"reconstructed.zip"
        restore_baseline(self.root,records,reconstructed)
        self.assertEqual(reconstructed.read_bytes(),data)
        with self.assertRaises(ValueError):
            restore_baseline(self.root,records[::-1],self.root/"wrong.zip")
        (directory/"previous-portable.part01").write_bytes(b"corrupt")
        with self.assertRaises(ValueError):
            restore_baseline(self.root,records,self.root/"corrupt.zip")
    def test_previous_stable_legacy_layout(self):
        old = {"BUILD-MANIFEST.json":json.dumps({"bundle":"0.1.1","components":[{"repo":"office-tools-platform","head":A}]}).encode(),
               "Apps/Office Mail Ticker/Demo.cmd":b"old demo",
               "Apps/Office Mail Ticker/OfficeMailTicker.exe":b"old",
               "LICENSE":b"MIT"}
        old["SHA256SUMS.txt"]="\n".join(digest(v)+"  "+k for k,v in sorted(old.items())).encode()
        with zipfile.ZipFile(self.old,"w") as z:
            z.writestr("Apps\\Office Mail Ticker\\",b"")
            for k,v in old.items():z.writestr(k.replace("/","\\"),v)
        args=dict(base_version="0.1.1",target_version="0.1.2",base_head=A,target_head=B,base_layout="legacy-flat-0.1.1")
        args["base_sha"]=digest(self.old.read_bytes())
        args["target_sha"]=make(self.new,"0.1.2",B,{"Apps/Office Mail Ticker/OfficeMailTicker.exe":b"new","LICENSE":b"MIT"})
        m=build(self.old,self.new,self.out,**args)
        self.assertEqual(m["base_layout"],"legacy-flat-0.1.1")
        self.assertEqual(m["channel"],"stable")
        self.assertEqual([x["path"] for x in m["removed_vendor_files"]],[ROOT+"Apps/Office Mail Ticker/Demo.cmd"])
        self.assertNotIn(ROOT+"LICENSE",[x["path"] for x in m["changed_files"]])
        with self.assertRaises(ValueError):
            build(self.old,self.new,self.root/"bad.zip",**(args|{"target_version":"0.1.2-beta014"}))
    def test_manifest_corruption(self):
        self.new.unlink()
        self.args["target_sha"]=make(self.new,self.args["target_version"],B,{"Apps/a":b"one"},{ROOT+"Apps/a":b"two"})
        with self.assertRaises(ValueError): build(self.old,self.new,self.out,**self.args)
if __name__=="__main__": unittest.main()
