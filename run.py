#!/usr/bin/env python3
"""
Simple script to run the Flask application
"""

from app import app

if __name__ == '__main__':
    print("="*50)
    print("Project Management System")
    print("="*50)
    print("Starting server...")
    print("Access the application at: http://localhost:5000")
    print("Press Ctrl+C to stop")
    print("="*50)
    
    app.run(
        host='0.0.0.0',
        port=5000,
        debug=True,
        use_reloader=True
    )