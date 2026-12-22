import io
import unittest
from openpyxl import Workbook, load_workbook
import new_site_adapter as A

class MinistryExportTests(unittest.TestCase):
    def fixture(self, omit=None):
        wb = Workbook()
        ws = wb.active
        ws.title = "الإبلاغ العام"
        wb.create_sheet("معايير البحث")
        fields = [(pair, key) for pair, key in A.MINISTRY_FIELDS.items() if key != omit]
        ws.append([pair[0] for pair, key in fields])
        ws.append([pair[1] for pair, key in fields])
        values = {"id": 1, "caseDiscoveryDate": "20/12/2026", "createdDate": "20/12/2026",
                  "gender": "ذكر", "age": 20, "ageType": "سنة", "homeHealthAdministration": "محلة ثانى",
                  "homeHealthOffice": "وحدة شويقى سعد", "incidentHealthAdministration": "إدارة أخرى",
                  "initialDiagnosis": "نزلة بردية", "caseResultCategory": "مشتبه"}
        ws.append([values.get(key) for pair, key in fields])
        f = io.BytesIO()
        wb.save(f)
        f.seek(0)
        return f

    def test_direct_export(self):
        out = A.maybe_convert(self.fixture())
        wb = load_workbook(out, read_only=True, data_only=True)
        header, row = list(wb.active.values)
        self.assertEqual(row[header.index("ResidenceDistrict")], "محلة ثانى")
        self.assertEqual(row[header.index("ReportingDistrict")], "إدارة أخرى")
        self.assertEqual(row[header.index("Sex")], "ذكر")
        wb.close()

    def test_missing_required_header(self):
        with self.assertRaises(ValueError):
            A.maybe_convert(self.fixture("homeHealthOffice"))

if __name__ == "__main__":
    unittest.main()
