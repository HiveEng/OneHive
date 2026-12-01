@echo off
cd /d "%~dp0web"
echo Starting OneHive at http://localhost:5173  (close this window to stop)
start "" http://localhost:5173
where py >nul 2>nul && (py -m http.server 5173 & goto :eof)
where python >nul 2>nul && (python -m http.server 5173 & goto :eof)
where npx >nul 2>nul && (npx --yes serve -l 5173 & goto :eof)
echo Could not find Python or Node.js. Install Python from https://www.python.org/downloads/ and try again.
pause
