from flask import Flask, render_template, request, redirect, url_for, jsonify
import pandas as pd
import os
from datetime import datetime
from data_handler import DataHandler

app = Flask(__name__)
app.config['SECRET_KEY'] = 'your-secret-key-here'

# Initialize data handler
DATA_PATH = "D:\My Storage\Department Learning\Data Analytics\PM Dashboard\project-management-system\PMO_Stagewise_Master_Corrected 1.xlsx"
data_handler = DataHandler(DATA_PATH)

@app.route('/')
def index():
    """Main dashboard"""
    projects = data_handler.get_all_projects()
    stats = data_handler.get_statistics()
    return render_template('index.html', projects=projects, stats=stats)    

@app.route('/timeline')
def timeline():
    """Timeline view with Gantt chart"""
    timeline_data = data_handler.get_timeline_data()
    gantt_data = data_handler.get_gantt_timeline_data()
    return render_template('timeline.html', timeline_data=timeline_data, gantt_data=gantt_data)

@app.route('/all-data')
def all_data():
    """Show all data from all sheets"""
    try:
        print("\n" + "="*50)
        print("Loading all sheets data...")
        print(f"Excel file path: {DATA_PATH}")
        print("="*50)
        
        # Verify file exists
        import os
        if not os.path.exists(DATA_PATH):
            error_msg = f"Excel file not found at: {DATA_PATH}"
            print(f"ERROR: {error_msg}")
            return render_template('all_data.html', all_sheets=[], error=error_msg)
        
        all_sheets = data_handler.get_all_sheets_data()
        
        print(f"\nTotal sheets retrieved: {len(all_sheets)}")
        for idx, sheet in enumerate(all_sheets):
            print(f"  Sheet {idx+1}: {sheet['name']} - {sheet['row_count']} rows, {sheet['col_count']} columns")
        
        print("="*50 + "\n")
        
        if not all_sheets:
            print("WARNING: No sheets data retrieved!")
            return render_template('all_data.html', all_sheets=[], error="No data found in Excel file")
        
        print(f"Passing {len(all_sheets)} sheets to template")
        return render_template('all_data.html', all_sheets=all_sheets)
    
    except Exception as e:
        print(f"ERROR in /all-data route: {e}")
        import traceback
        traceback.print_exc()
        return f"Error loading data: {str(e)}", 500

@app.route('/project/<project_name>')
def project_detail(project_name):
    """Project detail view"""
    project = data_handler.get_project_by_name(project_name)
    if project is None:
        return "Project not found", 404
    return render_template('project_detail.html', project=project)

@app.route('/api/projects')
def api_projects():
    """API endpoint for projects data"""
    projects = data_handler.get_all_projects()
    return jsonify(projects)

@app.route('/api/timeline')
def api_timeline():
    """API endpoint for timeline data"""
    timeline_data = data_handler.get_timeline_data()
    return jsonify(timeline_data)

@app.route('/api/all-sheets')
def api_all_sheets():
    """API endpoint for all sheets data"""
    all_sheets = data_handler.get_all_sheets_data()
    return jsonify(all_sheets)

@app.route('/update_status', methods=['POST'])
def update_status():
    """Update project status"""
    project_name = request.form.get('project_name')
    new_status = request.form.get('status')
    
    success = data_handler.update_status(project_name, new_status)
    
    if success:
        return redirect(url_for('index'))
    return "Update failed", 400

@app.route('/debug')
def debug():
    """Debug endpoint to check Excel file info"""
    import os
    info = {
        'Excel File Path': DATA_PATH,
        'File Exists': os.path.exists(DATA_PATH),
        'File Size': f"{os.path.getsize(DATA_PATH) / 1024:.2f} KB" if os.path.exists(DATA_PATH) else 'N/A',
        'Sheets Count': len(data_handler.get_all_sheets_data()),
    }
    
    all_sheets = data_handler.get_all_sheets_data()
    sheets_info = []
    for sheet in all_sheets:
        sheets_info.append({
            'Name': sheet['name'],
            'Rows': sheet['row_count'],
            'Columns': sheet['col_count']
        })
    
    html = "<h1>Debug Information</h1>"
    html += "<h2>File Info</h2><ul>"
    for key, value in info.items():
        html += f"<li><strong>{key}:</strong> {value}</li>"
    html += "</ul><h2>Sheets Info</h2><table border='1' style='border-collapse: collapse;'>"
    html += "<tr><th>Sheet Name</th><th>Rows</th><th>Columns</th></tr>"
    for sheet in sheets_info:
        html += f"<tr><td>{sheet['Name']}</td><td>{sheet['Rows']}</td><td>{sheet['Columns']}</td></tr>"
    html += "</table><br><a href='/'>Back to Dashboard</a>"
    return html

if __name__ == '__main__':
    app.run(host='0.0.0.0', port=5005, debug=True)