@echo off
echo Starting local server for Nonprofit Resilience Dashboard...
echo.
echo Dashboard will open at: http://localhost:8000/dashboard.html
echo.
echo Press Ctrl+C to stop the server when done.
echo.
start "" "http://localhost:8000/dashboard.html"
python -m http.server 8000
