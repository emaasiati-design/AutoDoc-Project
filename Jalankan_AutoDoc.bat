@echo off
cd /d "C:\Users\emanu\Downloads\Internship\Autodoc"
uv run streamlit run app.py --server.enableXsrfProtection=false --server.enableCORS=false
pause