# Google OAuth Setup For The Streamlit App

This Streamlit app now supports Google user OAuth so it can behave more like the R app.

## Files

Put the Google Desktop app client JSON here:

```text
.auth/credentials.json
```

After the first successful sign-in, the app will save the user token here:

```text
.auth/authorized_user.json
```

## How To Enable Edit Mode

1. In Google Cloud Console, create an OAuth client of type `Desktop app`.
2. Download the client JSON file.
3. Save it as `.auth/credentials.json` in the Streamlit project folder.
4. Run the app with:

```bash
streamlit run streamlit_app.py
```

5. In the app, open `Home`, `Input Data`, or `Admin`.
6. If the app is in cache mode, open the `Google Sheets Access` panel.
7. Click `Connect Google Account`.
8. Complete the Google sign-in flow in the browser window that opens.

## Important

- The Google account you sign in with must have access to the spreadsheet:
  `1g96QUJSQfVElRN4Fbb9AwIccOVL5nopq8FqNx2la4U4`
- If the spreadsheet is not shared with that account, sign-in can succeed but the app will still stay in cache mode.
- The local SQLite cache still lives at `db/blueberry.db`.
- Browsing and visualization can work from the cache even when Google access is unavailable.
