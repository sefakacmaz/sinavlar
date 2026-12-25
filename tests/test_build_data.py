import json
import tempfile
import unittest
import zipfile
from pathlib import Path

from scripts.build_data import build


def make_workbook(
    path: Path,
    correct_answer: str = "A) İsmet İnönü",
    question: str = "Atatürk'ün ardından kim seçildi?",
) -> None:
    workbook = """<?xml version="1.0" encoding="UTF-8"?>
    <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
      xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
      <sheets><sheet name="Sorular" sheetId="1" r:id="rId1"/></sheets>
    </workbook>"""
    relationships = """<?xml version="1.0" encoding="UTF-8"?>
    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>
    </Relationships>"""
    worksheet = f"""<?xml version="1.0" encoding="UTF-8"?>
    <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
      <sheetData>
        <row r="1">
          <c r="A1" t="inlineStr"><is><t>Soru No</t></is></c>
          <c r="B1" t="inlineStr"><is><t>Soru</t></is></c>
          <c r="C1" t="inlineStr"><is><t>Doğru Cevap</t></is></c>
          <c r="D1" t="inlineStr"><is><t>Yanlış Cevap 1</t></is></c>
          <c r="E1" t="inlineStr"><is><t>Yanlış Cevap 2</t></is></c>
          <c r="F1" t="inlineStr"><is><t>Yanlış Cevap 3</t></is></c>
          <c r="G1" t="inlineStr"><is><t>Yanlış Cevap 4</t></is></c>
        </row>
        <row r="2">
          <c r="A2"><v>1</v></c>
          <c r="B2" t="inlineStr"><is><t>{question}</t></is></c>
          <c r="C2" t="inlineStr"><is><t>{correct_answer}</t></is></c>
          <c r="D2" t="inlineStr"><is><t>B) Fahri Korutürk</t></is></c>
          <c r="E2" t="inlineStr"><is><t>C) Celal Bayar</t></is></c>
          <c r="F2" t="inlineStr"><is><t>D) Kenan Evren</t></is></c>
          <c r="G2" t="inlineStr"><is><t>E) Cemal Gürsel</t></is></c>
        </row>
        <row r="3"><c r="A3" t="inlineStr"><is><t> </t></is></c></row>
      </sheetData>
    </worksheet>"""
    with zipfile.ZipFile(path, "w") as archive:
        archive.writestr("xl/workbook.xml", workbook)
        archive.writestr("xl/_rels/workbook.xml.rels", relationships)
        archive.writestr("xl/worksheets/sheet1.xml", worksheet)


class BuildDataTests(unittest.TestCase):
    def test_sample_columns_create_ordered_options_and_increment_version_on_change(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary) / "data"
            course = root / "Okul" / "Bolum" / "Tarih"
            course.mkdir(parents=True)
            workbook = course / "sorular.xlsx"
            dist = Path(temporary) / "dist"
            make_workbook(workbook)

            self.assertEqual(build(root, dist), 1)
            output_path = dist / "courses" / "Okul" / "Bolum" / "Tarih.json"
            questions = json.loads(output_path.read_text(encoding="utf-8"))
            self.assertEqual(questions[0]["options"], [
                "İsmet İnönü",
                "Fahri Korutürk",
                "Celal Bayar",
                "Kenan Evren",
                "Cemal Gürsel",
            ])
            self.assertEqual(questions[0]["answer"], "A")
            self.assertEqual(questions[0]["sourceFile"], "Okul/Bolum/Tarih/sorular.xlsx")

            manifest_path = dist / "manifest.json"
            self.assertEqual(json.loads(manifest_path.read_text(encoding="utf-8"))["version"], 1)
            build(root, dist)
            self.assertEqual(json.loads(manifest_path.read_text(encoding="utf-8"))["version"], 1)

            make_workbook(workbook, question="Cumhurbaşkanlığına kim seçildi?")
            build(root, dist)
            self.assertEqual(json.loads(manifest_path.read_text(encoding="utf-8"))["version"], 2)

    def test_course_names_with_dots_keep_the_full_name_in_output_and_manifest(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary) / "data"
            course = root / "Okul" / "Bolum" / "WEB 2.0 Araçları"
            course.mkdir(parents=True)
            make_workbook(course / "sorular.xlsx")
            dist = Path(temporary) / "dist"

            self.assertEqual(build(root, dist), 1)

            output_path = dist / "courses" / "Okul" / "Bolum" / "WEB 2.0 Araçları.json"
            self.assertTrue(output_path.is_file())
            self.assertFalse((dist / "courses" / "Okul" / "Bolum" / "WEB 2.json").exists())
            manifest = json.loads((dist / "manifest.json").read_text(encoding="utf-8"))
            self.assertEqual(
                manifest["courses"]["Okul/Bolum/WEB 2.0 Araçları"],
                "https://raw.githubusercontent.com/sefakacmaz/sinavlar/main/"
                "dist/courses/Okul/Bolum/WEB%202.0%20Ara%C3%A7lar%C4%B1.json",
            )


if __name__ == "__main__":
    unittest.main()
