from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile


SCRIPT = Path(__file__).resolve().parents[1] / "skills/pptx-studio/scripts/finalize_pptx.py"
MANIFEST = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Override PartName="/ppt/presentation.xml"
 ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
<Override PartName="/metadata/custom%20properties.xml"
 ContentType="application/vnd.openxmlformats-officedocument.custom-properties+xml"/>
</Types>"""
CORE = """<cp:coreProperties
 xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
 xmlns:dc="http://purl.org/dc/elements/1.1/">
 <dc:title>季度汇报</dc:title><dc:creator>项目团队</dc:creator>
 <cp:lastModifiedBy>Ｃｏｄｅｘ</cp:lastModifiedBy><dc:description>python-doc</dc:description>
 <cp:keywords>Chat<![CDATA[GPT]]></cp:keywords>
</cp:coreProperties>"""
APP = """<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
 <Application>PptxGenJS</Application><AppVersion>4.0</AppVersion><Company>Acme</Company>
</Properties>"""
CUSTOM = """<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties"
 xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">
 <property name="Source"><vt:lpwstr>Quarterly plan</vt:lpwstr></property>
 <property name="OpenAITool"><vt:i4>1</vt:i4></property>
 <property name="Provenance"><vt:lpwstr>AI-generated</vt:lpwstr></property>
</Properties>"""
PAYLOAD = {
    "ppt/presentation.xml": b"<presentation/>",
    "ppt/slides/slide1.xml": b"<text>Article about ChatGPT</text>",
    "ppt/notesSlides/notesSlide1.xml": b"<text>Keep note</text>",
    "ppt/media/image.png": b"media",
    "ppt/embeddings/data.xlsx": b"embedded workbook",
}


class FinalizeTests(unittest.TestCase):
    def setUp(self):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.deck = Path(directory.name) / "测试 演示.pptx"

    def fixture(self, signed=False, core=CORE):
        with ZipFile(self.deck, "w") as package:
            package.writestr("[Content_Types].xml", MANIFEST)
            package.writestr("docProps/core.xml", core)
            package.writestr("docProps/app.xml", APP)
            package.writestr("metadata/custom properties.xml", CUSTOM)
            for part, data in PAYLOAD.items():
                package.writestr(part, data)
            if signed:
                package.writestr("_xmlsignatures/unused.xml", "<signature/>")

    def run_tool(self, *args):
        return subprocess.run(
            [sys.executable, str(SCRIPT), *args, str(self.deck)], capture_output=True, text=True
        )

    def test_cleans_properties_and_preserves_all_other_parts(self):
        self.fixture()
        before = self.deck.read_bytes()
        result = self.run_tool("--check")
        self.assertEqual(result.returncode, 1, result.stderr)
        self.assertIn("Found 7 document properties", result.stdout)
        self.assertEqual(self.deck.read_bytes(), before)
        result = self.run_tool()
        self.assertEqual(result.returncode, 0, result.stderr)
        with ZipFile(self.deck) as package:
            self.assertIsNone(package.testzip())
            self.assertEqual(package.read("[Content_Types].xml").decode(), MANIFEST)
            for part, data in PAYLOAD.items():
                self.assertEqual(package.read(part), data)
            core = package.read("docProps/core.xml").decode()
            self.assertIn("项目团队", core)
            self.assertIn("季度汇报", core)
            self.assertNotIn("lastModifiedBy", core)
            self.assertNotIn("keywords", core)
            app = package.read("docProps/app.xml").decode()
            self.assertIn("Acme", app)
            self.assertNotIn("AppVersion", app)
            self.assertNotIn("PptxGenJS", app)
            custom = package.read("metadata/custom properties.xml").decode()
            self.assertIn("Quarterly plan", custom)
            self.assertNotIn("OpenAITool", custom)
            self.assertNotIn("Provenance", custom)
        after = self.deck.read_bytes()
        self.assertEqual(self.run_tool("--check").returncode, 0)
        self.assertEqual(self.run_tool().returncode, 0)
        self.assertEqual(self.deck.read_bytes(), after)

    def test_signed_file_is_never_rewritten(self):
        self.fixture(signed=True)
        before = self.deck.read_bytes()
        self.assertEqual(self.run_tool("--check").returncode, 1)
        self.assertEqual(self.run_tool().returncode, 2)
        self.assertEqual(self.deck.read_bytes(), before)

    def test_invalid_properties_do_not_change_original(self):
        self.fixture(core="<broken")
        before = self.deck.read_bytes()
        self.assertEqual(self.run_tool().returncode, 2)
        self.assertEqual(self.deck.read_bytes(), before)
        self.assertEqual(list(self.deck.parent.iterdir()), [self.deck])


if __name__ == "__main__":
    unittest.main()
