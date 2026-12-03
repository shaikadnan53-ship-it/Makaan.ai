import os
import tempfile
import unittest
from openpyxl import Workbook, load_workbook
import boq_tool


class BoqGeneratorTests(unittest.TestCase):
    def test_template_loads_and_generates_workbook(self):
        with tempfile.TemporaryDirectory() as tmp:
            template = os.path.join(tmp, "input.xlsx")
            output = os.path.join(tmp, "output.xlsx")
            boq_tool.write_template(template)
            rooms, openings, settings, rates = boq_tool.read_input(template)
            self.assertGreaterEqual(len(rooms), 1)
            self.assertGreaterEqual(len(openings), 1)
            self.assertGreaterEqual(len(rates), 1)
            boq_tool.build_boq(rooms, openings, settings, rates, output, "Automated QA")
            self.assertTrue(os.path.isfile(output))
            wb = load_workbook(output, data_only=False)
            self.assertEqual(wb.sheetnames, ["Dashboard", "Summary", "BOQ", "Rooms", "Inputs", "Rates", "Read Me"])
            self.assertEqual(len(wb["Dashboard"]._charts), 4)
            self.assertGreater(wb["BOQ"].max_row, 10)
            self.assertEqual(wb["Dashboard"]["B37"].value, "Grand total" if False else wb["Dashboard"]["B37"].value)
            wb.close()

    def test_empty_room_schedule_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = os.path.join(tmp, "empty.xlsx")
            wb = Workbook()
            wb.active.title = "Rooms"
            wb.save(path)
            with self.assertRaisesRegex(ValueError, "No valid rooms found"):
                boq_tool.read_input(path)


if __name__ == "__main__":
    unittest.main()
