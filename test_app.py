import unittest
import os
from io import BytesIO
import openpyxl
from app import app

class ExcelComparatorTestCase(unittest.TestCase):
    def setUp(self):
        self.app = app.test_client()
        self.app.testing = True

    def create_excel(self, data):
        wb = openpyxl.Workbook()
        ws = wb.active
        # Clear default rows if any
        ws.delete_rows(1, ws.max_row)
        for row in data:
            ws.append(row)
        out = BytesIO()
        wb.save(out)
        out.seek(0)
        return out

    def test_compare_logic(self):
        print("Creating test Excel files...")
        # Excel 1: A1=10, B1=10
        file1 = self.create_excel([[10, 10]])
        # Excel 2: A1=5 (smaller->green), B1=20 (larger->red)
        file2 = self.create_excel([[5, 20]])

        print("Sending request to /compare...")
        response = self.app.post('/compare', data={
            'file1': (file1, 'file1.xlsx'),
            'file2': (file2, 'file2.xlsx')
        }, content_type='multipart/form-data')

        self.assertEqual(response.status_code, 200, "Response status code should be 200")
        self.assertIn('comparison_result.xlsx', response.headers.get('Content-Disposition', ''), "Should return an attachment")

        # Verify Content
        print("Verifying response content...")
        out_wb = openpyxl.load_workbook(BytesIO(response.data))
        ws = out_wb.active
        
        c1 = ws['A1']
        c2 = ws['B1']
        
        # Check colors
        # Green: 00FF00 -> likely '0000FF00' in openpyxl rgb property
        # Red: FF0000 -> likely '00FF0000'
        
        print(f"Cell A1 Value: {c1.value}, Color: {c1.fill.start_color.rgb}")
        print(f"Cell B1 Value: {c2.value}, Color: {c2.fill.start_color.rgb}")

        # Verify values match Excel 2 (since we are returning Excel 2 now)
        self.assertEqual(c1.value, 5, "Cell A1 value should be 5 (from Excel 2)")
        self.assertEqual(c2.value, 20, "Cell B1 value should be 20 (from Excel 2)")
        
        # We accept both with and without alpha prefix just in case
        # C6EFCE (Green), FFC7CE (Red)
        valid_greens = ['C6EFCE', '00C6EFCE', 'FFC6EFCE']
        valid_reds = ['FFC7CE', '00FFC7CE', 'FFFFC7CE']

        self.assertIn(c1.fill.start_color.rgb, valid_greens, "Cell A1 should be green")
        self.assertIn(c2.fill.start_color.rgb, valid_reds, "Cell B1 should be red")
        print("Verification successful!")

if __name__ == '__main__':
    unittest.main()
