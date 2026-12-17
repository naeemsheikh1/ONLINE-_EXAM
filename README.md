# ONLINE EXAM

## Google Apps Script backend

1. Create a standalone Google Apps Script project. Add `Code.gs` from this repository and add an HTML file named `index`; paste the contents of `index.html` into it.
2. In `index.html`, replace `window.OE_API` with the deployed Apps Script `/exec` URL.
3. Run `setup()` once from the Apps Script editor and authorize the requested Google Sheets and Drive permissions. It creates a new spreadsheet, the required data tabs, and a one-time teacher password. Save the password shown in the execution result; it cannot be recovered from the script.
4. Deploy as a web app, executing as your account. Allow access to anyone who needs to use the exam site, then deploy a new version after changes.
5. Open the deployed app, log in to **Teacher** with the generated password, change it, and save a Gemini API key in the **AI** tab if AI features are needed.

Teacher access controls and site settings are stored server-side, so refreshing the page does not reset them. The web app needs access to a Google account that owns the spreadsheet and uploaded files. PDF files added through the teacher panel are shared as **Anyone with the link: Viewer** so students can open them. Treat the teacher password and Gemini key as private; rotate them if exposed. Apps Script quotas and Google service limits apply. The `health=1` query parameter checks whether the deployment is responding.