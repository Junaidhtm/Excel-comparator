import os
from flask import Flask, render_template, request, send_file, flash, redirect, url_for
import openpyxl
from openpyxl.styles import PatternFill
from io import BytesIO

app = Flask(__name__)
app.secret_key = 'supersecretkey'  # Needed for flashing messages

@app.route('/')
def index():
    return render_template('index.html')

@app.route('/compare', methods=['POST'])
def compare():
    if 'file1' not in request.files or 'file2' not in request.files:
        flash('No file part')
        return redirect(request.url)
    
    file1 = request.files['file1']
    file2 = request.files['file2']

    if file1.filename == '' or file2.filename == '':
        flash('No selected file')
        return redirect(request.url)

    try:
        # Load workbooks
        wb1 = openpyxl.load_workbook(file1)
        wb2 = openpyxl.load_workbook(file2)
        
        # We will create a new workbook for the output to avoid modifying originals
        # For simplicity, we can clone wb1 or start fresh. 
        # Requirement: "provide the excel on different sheet" - interpreted as a new file.
        # Let's create a new workbook and copy values from wb1, then color based on check against wb2.
        
        # Actually, it's easier to load wb1, apply styles, and save as new.
        # But we need to compare against wb2.
        
        # Fills - Using lighter pastel colors for better readability
        # Green: Light pastel green (Standard Excel "Good")
        green_fill = PatternFill(start_color='C6EFCE', end_color='C6EFCE', fill_type='solid')
        # Red: Light pastel red (Standard Excel "Bad")
        red_fill = PatternFill(start_color='FFC7CE', end_color='FFC7CE', fill_type='solid')

        # Requirement: "compare with Excel 1 and output the color coding in Excel 2"
        ws1 = wb1.active
        ws2 = wb2.active
        
        # Iterate through rows and columns of ws2 (Excel 2 is the target output)
        for row in ws2.iter_rows():
            for cell in row:
                # Get corresponding cell in ws1
                try:
                    # cell is from ws2
                    cell1 = ws1[cell.coordinate]
                    val1 = cell1.value
                    val2 = cell.value
                    
                    # Ensure both are comparable numbers
                    if isinstance(val1, (int, float)) and isinstance(val2, (int, float)):
                        if val2 < val1:
                            cell.fill = green_fill # Apply to Excel 2
                        elif val2 > val1:
                            cell.fill = red_fill   # Apply to Excel 2
                            
                except KeyError:
                    # Cell doesn't exist in ws1, skip comparison
                    pass
                except Exception as e:
                    # Keep checking other cells
                    continue

        # Save wb2 to BytesIO
        output = BytesIO()
        wb2.save(output)
        output.seek(0)

        
        return send_file(output, download_name="comparison_result.xlsx", as_attachment=True)

    except Exception as e:
        flash(f'An error occurred: {str(e)}')
        return redirect(url_for('index'))

if __name__ == '__main__':
    app.run(debug=True)
