import os
from flask import Flask, render_template, request, redirect, url_for, session, flash
from googletrans import Translator
from database import import_excel, fetch_universities, fetch_all_fields, get_db_connection

app = Flask(__name__)
app.secret_key = 'your_secret_key_here' # Required for session & flash messages
UPLOAD_FOLDER = 'uploads'
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

@app.route('/')
def index():
    university = session.get('university', "")
    theme = session.get('theme', 'Light')
    fields = fetch_all_fields()
    return render_template('index.html', university=university, theme=theme, fields=fields)

@app.route('/settings', methods=['GET', 'POST'])
def settings():
    if request.method == 'POST':
        # Handle Excel File Uploads
        if 'upload_excel' in request.files or 'update_excel' in request.files:
            file = request.files.get('upload_excel') or request.files.get('update_excel')
            if file and file.filename.endswith('.xlsx'):
                filepath = os.path.join(UPLOAD_FOLDER, file.filename)
                file.save(filepath)
                import_excel(filepath)
                flash('Excel file imported successfully!', 'success')
            else:
                flash('Please upload a valid .xlsx file.', 'danger')
        
        # Handle Settings Saving
        if 'university' in request.form:
            session['university'] = request.form.get('university')
            session['theme'] = request.form.get('theme')
            
            # Google Translate logic (from original code)
            lang = request.form.get('language')
            session['language'] = lang
            translator = Translator()
            if lang == 'French':
                try:
                    translated = translator.translate("Back", src='en', dest='fr').text
                    session['back_text'] = translated
                except:
                    session['back_text'] = "Dos"
            else:
                session['back_text'] = "Back"
                
            flash('Settings updated.', 'success')
            return redirect(url_for('index'))

    universities = fetch_universities()
    current_uni = session.get('university', '')
    current_theme = session.get('theme', 'Light')
    current_lang = session.get('language', 'English')
    
    return render_template('settings.html', 
                           universities=universities, 
                           current_uni=current_uni,
                           current_theme=current_theme,
                           current_lang=current_lang)

@app.route('/search', methods=['POST'])
def search():
    uni = session.get('university')
    if not uni:
        flash("Please Select University From Setting", "danger")
        return redirect(url_for('index'))

    # Extract dynamic form arrays
    search_fields = request.form.getlist('search_by[]')
    title_parts = request.form.getlist('title_input[]')
    drop_parts = request.form.getlist('operator[]') # AND / OR

    where_clauses = []
    for i in range(len(title_parts)):
        clean_title = title_parts[i].replace("'", "''")
        where_clauses.append(f"{search_fields[i]} LIKE '%{clean_title}%'")

    # Construct WHERE clause matching PyQt logic
    where_clause = where_clauses[0]
    for i in range(1, len(where_clauses)):
        operator = drop_parts[i-1]
        where_clause += f" {operator} {where_clauses[i]}"

    column_name = uni.replace(" ", "_").replace("-", "_")
    
    conn = get_db_connection()
    try:
        query = f"SELECT {column_name}, title, Publisher, Platform_YOP, Platform_eISBN, OCN FROM ebooks WHERE {where_clause}"
        results = conn.execute(query).fetchall()
    except Exception as e:
        results = []
        flash(f"Search Error: {str(e)}", "danger")
    finally:
        conn.close()

    return render_template('results.html', results=results, column_name=column_name, back_text=session.get('back_text', 'Back'))

if __name__ == "__main__":
    app.run(debug=True)