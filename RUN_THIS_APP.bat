@echo off
cd /d "%~dp0"
echo Running H105 DETAILED PRECEDENCE OR-TOOLS BALANCER V45.
python -m pip install -r requirements.txt
python -m streamlit run "H105_DETAILED_PRECEDENCE_ORTOOLS_V45.py" --server.port 8554
pause
