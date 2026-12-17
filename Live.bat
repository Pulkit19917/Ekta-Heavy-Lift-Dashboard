@echo off

rem Starts the dashboard. Run it from anywhere - the folder is found automatically.
pushd "%~dp0modules"
python -m streamlit run Live_A.py
popd

pause
