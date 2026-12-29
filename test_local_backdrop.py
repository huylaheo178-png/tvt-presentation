import json, tempfile, unittest
from pathlib import Path
import backdrops, release
class LocalTests(unittest.TestCase):
    def test_no_mapping_and_valid_mapping(self):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as d:
            r=Path(d); self.assertEqual(backdrops.local_drum_deck(r),backdrops.DRUM_DECK)
            f=r/"backdrop-local.json"; f.write_text(json.dumps({"drum_deck":"a"*64}),encoding="utf8")
            self.assertEqual(backdrops.local_drum_deck(r),"a"*64)
            f.write_text("{}",encoding="utf8"); self.assertEqual(backdrops.local_drum_deck(r),backdrops.DRUM_DECK)
    def test_invalid_and_oversize(self):
        with tempfile.TemporaryDirectory(dir=Path.cwd()) as d:
            r=Path(d); f=r/"backdrop-local.json"
            for raw in ("x"*257,json.dumps({"drum_deck":"a"*65}),json.dumps({"drum_deck":"a"*64,"extra":1})):
                f.write_text(raw,encoding="utf8"); self.assertEqual(backdrops.local_drum_deck(r),backdrops.DRUM_DECK)
    def test_key_must_be_outside_source(self):
        with self.assertRaises(ValueError): release.private_path(str(release.ROOT/"production.private"))
        with self.assertRaises(ValueError): release.private_path("relative.private")
        self.assertEqual(release.private_path(str(release.ROOT.parent/"production.private")),release.ROOT.parent/"production.private")
if __name__=="__main__": unittest.main()
