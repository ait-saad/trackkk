from flask import Flask, render_template, request, jsonify
import openpyxl
from openpyxl.utils import get_column_letter
import os
import stat
import shutil
import tempfile

app = Flask(__name__)

EXCEL_PATH = "Daily_Progress_Tracker_60Days.xlsx"
SHEET_NAME = "Progress Tracker"

@app.route("/")
def index():
    # Charger les habitudes depuis Excel
    wb = openpyxl.load_workbook(EXCEL_PATH)
    ws = wb[SHEET_NAME]
    habits = [ws.cell(row=r, column=1).value for r in range(2, ws.max_row + 1)
              if ws.cell(row=r, column=1).value not in [None, "Global Daily Average"]]
    wb.close()
    return render_template("index.html", habits=habits)

@app.route("/submit", methods=["POST"])
def submit():
    try:
        data = request.json  # Recevoir un dict { habit_name: rating }
        
        # Load habits from Excel to get the correct order
        wb_temp = openpyxl.load_workbook(EXCEL_PATH)
        ws_temp = wb_temp[SHEET_NAME]
        excel_habits = [ws_temp.cell(row=r, column=1).value for r in range(2, ws_temp.max_row + 1)
                       if ws_temp.cell(row=r, column=1).value not in [None, "Global Daily Average"]]
        wb_temp.close()
        
        # Order ratings according to Excel habits order
        ratings = [float(data["ratings"][habit]) for habit in excel_habits]

        # Create a temporary copy to work with
        temp_file = None
        try:
            # Create temporary file
            with tempfile.NamedTemporaryFile(delete=False, suffix='.xlsx') as tmp:
                temp_file = tmp.name
            
            # Copy original to temp
            shutil.copy2(EXCEL_PATH, temp_file)
            
            # Work with the temporary file
            wb = openpyxl.load_workbook(temp_file)
            ws = wb[SHEET_NAME]

            # Trouver la prochaine colonne vide
            headers = [cell.value for cell in ws[1]]
            day_columns = [i for i, h in enumerate(headers, start=1) if isinstance(h, str) and h.startswith("Day")]
            next_col = None
            for col in day_columns:
                if ws.cell(row=2, column=col).value is None:
                    next_col = col
                    break

            if not next_col:
                wb.close()
                if temp_file and os.path.exists(temp_file):
                    os.unlink(temp_file)
                return jsonify({"message": "Toutes les 60 journées sont déjà remplies !"})

            # Écrire les valeurs dans la colonne correspondante
            for i, value in enumerate(ratings, start=2):
                ws.cell(row=i, column=next_col, value=float(value))

            # Mettre à jour la moyenne globale
            global_row = None
            for r in range(1, ws.max_row + 1):
                if ws.cell(row=r, column=1).value == "Global Daily Average":
                    global_row = r
                    break
            if global_row:
                col_letter = get_column_letter(next_col)
                formula = f"=AVERAGE({col_letter}2:{col_letter}{len(ratings)+1})"
                ws.cell(row=global_row, column=next_col, value=formula)

            # Save to temporary file first
            wb.save(temp_file)
            wb.close()
            
            # Now replace the original file
            shutil.move(temp_file, EXCEL_PATH)
            
        except Exception as save_error:
            # Clean up temp file if it exists
            if temp_file and os.path.exists(temp_file):
                try:
                    os.unlink(temp_file)
                except:
                    pass
            raise save_error

        return jsonify({"message": "✅ Progression sauvegardée avec succès !"})
    
    except PermissionError as e:
        return jsonify({"message": f"❌ Erreur de permission: {str(e)}. Fermez Excel si ouvert."}), 500
    except Exception as e:
        return jsonify({"message": f"❌ Erreur: {str(e)}"}), 500

if __name__ == "__main__":
    app.run(debug=True)
