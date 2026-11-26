# Photo to Word

A static web tool that matches numbered passport photos (`1..n`) with an Excel or CSV sheet and generates a Word (`.docx`) file for each entry.

## Files

- `index.html`, `styles.css`, `app.js` — Client-side website ready for GitHub Pages
- `photos/` — Sample dummy passport photos (`1.jpg` to `6.jpg`, including vertical, horizontal, and EXIF-rotated photos)
- `responses.xlsx` — Sample Google Form response Excel file

## Publish on GitHub Pages

1. Push this folder to a public GitHub repository.
2. Open the repository **Settings -> Pages**.
3. Under **Source**, choose **Deploy from a branch**, select `main` and `/ (root)`, and click **Save**.
4. Open the published GitHub Pages URL and click **Load sample data** to test immediately, or upload your own Excel sheet and `1..n` photos.
