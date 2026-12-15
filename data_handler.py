import pandas as pd
import openpyxl
from datetime import datetime

class DataHandler:
    """Handles all data operations with the Excel database"""
    
    def __init__(self, excel_path):
        self.excel_path = excel_path
        self.df = None
        self.load_data()
    
    def load_data(self):
        """Load data from Excel file"""
        try:
            self.df = pd.read_excel(self.excel_path)
            # Convert all columns to string to handle mixed types
            for col in self.df.columns:
                self.df[col] = self.df[col].astype(str)
        except Exception as e:
            print(f"Error loading data: {e}")
            self.df = pd.DataFrame()
    
    def get_all_projects(self):
        """Get all projects with their basic info"""
        if self.df.empty:
            return []
        
        projects = []
        # Columns are: Model, YVF, YVF.1, YVF.2, YBB, YBB.1
        # Each column represents a project variant
        for col in self.df.columns:
            if col == 'Model':
                continue
            
            project = {
                'name': col,
                'vehicle_type': self.df[self.df['Model'] == 'Vehicle Type'][col].values[0] if len(self.df[self.df['Model'] == 'Vehicle Type']) > 0 else 'N/A',
                'destination': self.df[self.df['Model'] == 'Destination'][col].values[0] if len(self.df[self.df['Model'] == 'Destination']) > 0 else 'N/A',
                'transmission': self.df[self.df['Model'] == 'Transmission'][col].values[0] if len(self.df[self.df['Model'] == 'Transmission']) > 0 else 'N/A',
                'engine': self.df[self.df['Model'] == 'Engine '][col].values[0] if len(self.df[self.df['Model'] == 'Engine ']) > 0 else 'N/A',
                'status': self.df[self.df['Model'] == 'Status'][col].values[0] if len(self.df[self.df['Model'] == 'Status']) > 0 else 'N/A',
            }
            projects.append(project)
        
        return projects
    
    def get_project_by_name(self, project_name):
        """Get detailed information for a specific project"""
        if self.df.empty or project_name not in self.df.columns:
            return None
        
        project = {'name': project_name}
        
        for idx, row in self.df.iterrows():
            milestone = row['Model']
            value = row[project_name]
            project[milestone] = value
        
        return project
    
    def get_timeline_data(self):
        """Get timeline data for all projects"""
        if self.df.empty:
            return []
        
        # All milestone types we track (including PP - Pre-Production)
        timeline_rows = ['DP Start', 'DP End',
                        'DP Start', 'DP End',  # Design Prototype phase
                        'PP Start', 'PP End',  # Pre-Production phase
                        'MPP Start', 'MPP End', 
                        'Pilot Start', 'Pilot End', 
                        'SOP Start', 'SOP End',
                        'Mule Start', 'Mule End']
        
        print(f"\nTracking {len(timeline_rows)} milestone types:")
        print(f"  {', '.join(timeline_rows)}")
        
        timeline_df = self.df[self.df['Model'].isin(timeline_rows)]
        
        timeline_data = []
        for col in timeline_df.columns:
            if col == 'Model':
                continue
            
            project_timeline = {'project': col, 'milestones': []}
            
            for milestone in timeline_rows:
                row_data = timeline_df[timeline_df['Model'] == milestone]
                if not row_data.empty:
                    date_value = row_data[col].values[0]
                    if date_value and date_value != '-':
                        project_timeline['milestones'].append({
                            'name': milestone,
                            'date': date_value
                        })
            
            timeline_data.append(project_timeline)
        
        return timeline_data
    
    def get_statistics(self):
        """Get project statistics"""
        if self.df.empty:
            return {'total_projects': 0, 'active': 0, 'completed': 0, 'not_started': 0}
        
        projects = self.get_all_projects()
        total = len(projects)
        
        statuses = [p['status'] for p in projects]
        not_started = statuses.count('Not Started')
        active = statuses.count('Active')
        completed = statuses.count('Completed')
        
        return {
            'total_projects': total,
            'not_started': not_started,
            'active': active,
            'completed': completed
        }
    
    def update_status(self, project_name, new_status):
        """Update project status"""
        try:
            if project_name not in self.df.columns:
                return False
            
            # Update in-memory dataframe
            status_idx = self.df[self.df['Model'] == 'Status'].index[0]
            self.df.at[status_idx, project_name] = new_status
            
            # Save back to Excel
            self.df.to_excel(self.excel_path, index=False)
            
            return True
        except Exception as e:
            print(f"Error updating status: {e}")
            return False
    
    def get_all_sheets_data(self):
        """Get data from all sheets in the Excel file"""
        all_sheets = []
        
        try:
            # Verify file exists
            import os
            if not os.path.exists(self.excel_path):
                print(f"ERROR: Excel file not found at {self.excel_path}")
                return []
            
            print(f"Loading all sheets from: {self.excel_path}")
            
            # Read all sheet names using ExcelFile context manager
            with pd.ExcelFile(self.excel_path, engine='openpyxl') as excel_file:
                sheet_names = excel_file.sheet_names
                print(f"Found {len(sheet_names)} sheets: {sheet_names}")
                
                for sheet_name in sheet_names:
                    try:
                        print(f"Processing sheet: {sheet_name}")
                        
                        # Read each sheet with all data
                        df_sheet = pd.read_excel(
                            self.excel_path, 
                            sheet_name=sheet_name,
                            engine='openpyxl',
                            na_filter=False  # Prevent NaN conversion
                        )
                        
                        print(f"  - Shape: {df_sheet.shape} (rows × columns)")
                        
                        # Handle empty sheets
                        if df_sheet.empty:
                            print(f"  - WARNING: Sheet '{sheet_name}' is empty")
                            all_sheets.append({
                                'name': sheet_name,
                                'columns': [],
                                'data': [],
                                'row_count': 0,
                                'col_count': 0
                            })
                            continue
                        
                        # Clean column names (remove unnamed columns)
                        df_sheet.columns = [str(col) if not str(col).startswith('Unnamed:') else f'Column_{i}' 
                                          for i, col in enumerate(df_sheet.columns)]
                        
                        # Convert to string and handle NaN/None values
                        for col in df_sheet.columns:
                            df_sheet[col] = df_sheet[col].fillna('')  # Replace NaN with empty string
                            df_sheet[col] = df_sheet[col].astype(str)  # Convert to string
                            df_sheet[col] = df_sheet[col].replace('nan', '')  # Clean up 'nan' strings
                            df_sheet[col] = df_sheet[col].replace('<NA>', '')  # Clean up '<NA>' strings
                        
                        # Convert dataframe to list of dictionaries
                        data_dict = df_sheet.to_dict('records')
                        columns = df_sheet.columns.tolist()
                        
                        sheet_info = {
                            'name': sheet_name,
                            'columns': columns,
                            'data': data_dict,
                            'row_count': len(df_sheet),
                            'col_count': len(columns)
                        }
                        
                        all_sheets.append(sheet_info)
                        print(f"  - Successfully loaded: {len(data_dict)} rows, {len(columns)} columns")
                        
                    except Exception as sheet_error:
                        print(f"ERROR processing sheet '{sheet_name}': {sheet_error}")
                        import traceback
                        traceback.print_exc()
                        # Add error sheet placeholder
                        all_sheets.append({
                            'name': f"{sheet_name} (Error)",
                            'columns': ['Error'],
                            'data': [{'Error': str(sheet_error)}],
                            'row_count': 1,
                            'col_count': 1
                        })
            
            print(f"Successfully loaded {len(all_sheets)} sheets total")
            return all_sheets
            
        except Exception as e:
            print(f"CRITICAL ERROR loading Excel file: {e}")
            import traceback
            traceback.print_exc()
            # Return error information
            return [{
                'name': 'Error Loading File',
                'columns': ['Error Message', 'File Path'],
                'data': [{
                    'Error Message': str(e),
                    'File Path': self.excel_path
                }],
                'row_count': 1,
                'col_count': 2
            }]
    
    def get_gantt_timeline_data(self):
        """Get timeline data formatted for Gantt chart visualization"""
        if self.df.empty:
            return {'projects': [], 'months': [], 'year_spans': []}
        
        import calendar
        from datetime import datetime
        from dateutil import parser
        
        # Define milestone types and their display info - Updated colors for modern enterprise theme
        milestone_types = {
            'DP Plan': {'label': 'DP', 'type': 'point', 'color': '#3B82F6'},
            'DP Actual': {'label': 'DP', 'type': 'point', 'color': '#3B82F6'},
            'DP Start': {'label': 'DP', 'type': 'start', 'color': '#3B82F6'},
            'DP End': {'label': 'DP', 'type': 'end', 'color': '#3B82F6'},
            'PP Start': {'label': 'PP', 'type': 'start', 'color': '#22C55E'},
            'PP End': {'label': 'PP', 'type': 'end', 'color': '#22C55E'},
            'MPP Start': {'label': 'MPP', 'type': 'start', 'color': '#F59E0B'},
            'MPP End': {'label': 'MPP', 'type': 'end', 'color': '#F59E0B'},
            'Pilot Start': {'label': 'PILOT', 'type': 'start', 'color': '#8B5CF6'},
            'Pilot End': {'label': 'PILOT', 'type': 'end', 'color': '#8B5CF6'},
            'SOP Start': {'label': 'SOP', 'type': 'start', 'color': '#EF4444'},
            'SOP End': {'label': 'SOP', 'type': 'end', 'color': '#EF4444'},
            'Mule Start': {'label': 'MULE', 'type': 'start', 'color': '#4F6BFF'},
            'Mule End': {'label': 'MULE', 'type': 'end', 'color': '#4F6BFF'}
        }
        
        # Collect all dates to determine timeline range
        all_dates = []
        for col in self.df.columns:
            if col == 'Model':
                continue
            for milestone_name in milestone_types.keys():
                row_data = self.df[self.df['Model'] == milestone_name]
                if not row_data.empty:
                    date_str = row_data[col].values[0]
                    if date_str and date_str != '-' and date_str != 'nan':
                        try:
                            date_obj = parser.parse(date_str, dayfirst=False)
                            all_dates.append(date_obj)
                        except:
                            pass
        
        if not all_dates:
            return {'projects': [], 'months': [], 'year_spans': []}
        
        # Determine timeline range (add 1 month buffer on each side)
        min_date = min(all_dates)
        max_date = max(all_dates)
        
        # Generate month columns
        months = []
        current_date = min_date.replace(day=1)
        while current_date <= max_date:
            months.append({
                'year': current_date.year,
                'month': current_date.month,
                'month_name': calendar.month_abbr[current_date.month],
                'date_key': f"{current_date.year}-{current_date.month:02d}"
            })
            # Move to next month
            if current_date.month == 12:
                current_date = current_date.replace(year=current_date.year + 1, month=1)
            else:
                current_date = current_date.replace(month=current_date.month + 1)
        
        # Calculate year spans for header
        year_spans = []
        current_year = None
        year_count = 0
        for month in months:
            if month['year'] != current_year:
                if current_year is not None:
                    year_spans.append({'year': current_year, 'span': year_count})
                current_year = month['year']
                year_count = 1
            else:
                year_count += 1
        if current_year is not None:
            year_spans.append({'year': current_year, 'span': year_count})
        
        # Build project data with positioned milestones
        projects = []
        for col in self.df.columns:
            if col == 'Model':
                continue
            
            # Get project info
            project_name = col
            vehicle_type = self.df[self.df['Model'] == 'Vehicle Type'][col].values[0] if len(self.df[self.df['Model'] == 'Vehicle Type']) > 0 else ''
            destination = self.df[self.df['Model'] == 'Destination'][col].values[0] if len(self.df[self.df['Model'] == 'Destination']) > 0 else ''
            transmission = self.df[self.df['Model'] == 'Transmission'][col].values[0] if len(self.df[self.df['Model'] == 'Transmission']) > 0 else ''
            engine = self.df[self.df['Model'] == 'Engine '][col].values[0] if len(self.df[self.df['Model'] == 'Engine ']) > 0 else ''
            status = self.df[self.df['Model'] == 'Status'][col].values[0] if len(self.df[self.df['Model'] == 'Status']) > 0 else ''
            
            # Collect milestones with their positions
            milestones = []
            for milestone_name, milestone_info in milestone_types.items():
                row_data = self.df[self.df['Model'] == milestone_name]
                if not row_data.empty:
                    date_str = row_data[col].values[0]
                    if date_str and date_str != '-' and date_str != 'nan':
                        try:
                            date_obj = parser.parse(date_str, dayfirst=False)
                            date_key = f"{date_obj.year}-{date_obj.month:02d}"
                            
                            # Find position in months array
                            position = next((i for i, m in enumerate(months) if m['date_key'] == date_key), None)
                            
                            if position is not None:
                                milestones.append({
                                    'name': milestone_name,
                                    'label': milestone_info['label'],
                                    'type': milestone_info['type'],
                                    'color': milestone_info['color'],
                                    'date': date_str,
                                    'position': position,
                                    'date_key': date_key
                                })
                        except Exception as e:
                            print(f"Error parsing date for {project_name} - {milestone_name}: {date_str} - {e}")
            
            # Sort milestones by milestone type order (MULE -> DP -> PP -> MPP -> PILOT -> SOP)
            milestone_order = {
                "MULE": 1,
                "DP": 2,
                "PP": 3,
                "MPP": 4,
                "PILOT": 5,
                "SOP": 6
            }
            milestones.sort(key=lambda m: milestone_order.get(m["label"], 999))
            
            projects.append({
                'name': project_name,
                'vehicle_type': vehicle_type,
                'destination': destination,
                'transmission': transmission,
                'engine': engine,
                'status': status,
                'milestones': milestones
            })
        
        # Add MODEL grouping logic
        # Extract parent model from project name (text before first period)
        for project in projects:
            project_name = project['name']
            # If project name contains a period, extract parent model
            if '.' in project_name:
                project['model_group'] = project_name.split('.')[0]
            else:
                # If no period, the project name IS the model
                project['model_group'] = project_name
        
        # Group projects by model and add rowspan information
        from collections import OrderedDict
        model_groups = OrderedDict()
        for project in projects:
            model = project['model_group']
            if model not in model_groups:
                model_groups[model] = []
            model_groups[model].append(project)
        
        # Add grouping metadata to each project
        for model, group_projects in model_groups.items():

            group_size = len(group_projects)
            for i, project in enumerate(group_projects):
                project['is_first_in_group'] = (i == 0)
                project['group_size'] = group_size
        
        return {
            'projects': projects,
            'months': months,
            'year_spans': year_spans
        }