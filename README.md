<<<<<<< HEAD
# AUSC Society Application Portal

## Included project structure

- `app.py` — Flask backend and Excel application storage.
- `templates/index.html` — website, animated society doors, door-specific application form, and council cards.
- `static/css/style.css` — the website's external stylesheet (you do not need to create a CSS file yourself).
- `static/images/` — replaceable image files for President, Vice President, General Secretary, Treasurer, Media Head, and Events Head.
- `static/images/societies/` — place society images here if you add them to the design later.
- `data/` — Excel workbook is created automatically after the first run.

## Add real council photos

Open `static/images/` and replace the sample JPG files with real photos. Keep the exact filenames:

- `president.jpg`
- `vice-president.jpg`
- `general-secretary.jpg`
- `treasurer.jpg`
- `media-head.jpg`
- `events-head.jpg`

Use JPG/JPEG images and keep the same filenames. The President photo is also used in the profile card. Refresh the website after replacing photos. Do not put private student images in a public repository without permission.

## Update council details

In `templates/index.html`, search for `var R = [` (the Council data list). Replace each sample `name`, `cls`, `email`, and `phone` with the correct member details. Keep each image path and role intact unless you also rename its matching file.

## Run on Windows PowerShell

```powershell
cd C:\path\to\AUSC_Society_Application_Portal
py -m venv .venv
.\.venv\Scripts\Activate.ps1
py -m pip install -r requirements.txt
py app.py
```

Open `http://127.0.0.1:5000`. Keep the terminal open while using the site.

## Applications Excel file

The workbook is created automatically at `data\society_applications.xlsx` after the first run. Close the workbook in Excel before students submit applications. Back up the `data` folder regularly.

## Application rules in this build

- Opening a society door selects that society automatically.
- Student chooses one additional, different society.
- Coordinator or Treasurer is selected for each society.
- Minimum CGPA is 2.20.
- Duplicate SAP IDs are rejected.
- Each accepted application is saved in the Excel workbook.

## Important

The JPG files included initially are labelled placeholders, not real people. Replace them with the actual authorized photos. For students using the portal from other devices, deploy this Flask project on an always-on server and share its HTTPS URL; a local `127.0.0.1` address only works on the same computer.
=======
# aror-university-societies-council
A web-based student societies recruitment and application portal for Aror University, developed using Flask, HTML, CSS, and JavaScript.
>>>>>>> 1049475a381c04e48bac4132074cc40fe9886943
