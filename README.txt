Billet Thermal Dashboard
Run: python -m pip install -r requirements.txt
Then: python -m streamlit run streamlit_app.py
The app reads the SharePoint workbook anonymously (read-only), with the bundled Excel as fallback. Slider range is 0–30 seconds and opens at 30 seconds. The cross-section and 3D view preserve the original 3x3x3 / 27-node division.
