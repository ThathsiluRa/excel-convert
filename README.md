# Attendance Splitter (Client-side)

This is a single-page client-side web app that parses an attendance Excel file in the browser and shows a per-employee A4-style preview. It uses no server — everything runs locally in the browser using SheetJS (xlsx).

## How to use

1. Open `index.html` in a modern browser (Chrome/Edge/Firefox). For large files or CORS restrictions, serve the folder locally:

   ```bash
   # macOS / Linux (python 3)
   python3 -m http.server 8000
   # then open http://localhost:8000 in your browser
   ```

2. Upload your `.xlsx` file.
3. The app will auto-detect the sheet and header. It groups rows by `Employee ID` (preferred) or `Name` and auto-selects the first employee for preview.
4. Use the "Print Preview" button to print the per-employee A4 view from your browser.

## Notes and limitations

- Works entirely in the browser. No file leaves your machine.
- For very large Excel files memory may be a concern depending on your device.
- The app renders previews only; the split/download feature was removed. If you need downloads (per-employee Excel or ZIP), I can re-enable that.

## Enhancements you might want

- Add progress feedback for very large files.
- Let user choose which columns to include.
- Consolidate files into folders per department.

## Deploying

See `DEPLOY.md` for a one-time quick guide to initialize a Git repo, push to GitHub and import into Vercel for static hosting.
