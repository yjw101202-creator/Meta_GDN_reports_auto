# Meta/GDN Report Generator

Meta Excel and GDN CSV files are uploaded through a web page, then the app generates the approved `.xlsx` report format with preview and download pages.

## Render Deploy

1. Push this folder to a GitHub repository.
2. In Render, create a new **Web Service** from the repository.
3. Render can read `render.yaml` automatically. If setting values manually:
   - Build Command: `pip install -r requirements.txt`
   - Start Command: `gunicorn app:app --bind 0.0.0.0:$PORT --workers 1 --threads 4 --timeout 180`
   - Health Check Path: `/health`

## Notes

- Uploaded raw files and generated Excel files are stored on the service filesystem. On Render's normal web service filesystem, these files should be treated as temporary.
- For long-term file storage or audit history, connect S3, Google Drive, or another persistent storage service later.
- The report generator currently expects:
  - Meta workbook sheet: `Raw Data Report`
  - GDN file: UTF-16 tab-separated CSV exported in the current GDN format
