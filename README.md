# HaloWC Attendance Registration App

A Streamlit app for collecting HaloWC attendance information, uploaded armor photos, and exporting a clean Excel spreadsheet with each user's photo displayed on their row.

## Features

- Public registration form
- Armor photo upload
- Automatic photo resizing and square thumbnail creation
- SQLite database storage
- Admin dashboard with password protection
- Search and filters
- Excel export with embedded photo thumbnails
- ZIP export of original photos
- Delete entries from the admin dashboard

## Fields Collected

- First Name
- Last Name
- Forum Username
- Email
- Purchased Ticket? Y/N
- Handler? Y/N
- Concert? Y/N
- Cosplay Contest? Y/N
- Makers Contest? Y/N
- Social Media Handles
- Armor Photo

## Run Locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Admin Password

Set one of these before running:

```bash
export HALOWC_ADMIN_PASSWORD="your-password"
```

Or add this to `.streamlit/secrets.toml`:

```toml
ADMIN_PASSWORD = "your-password"
```

If no password is set, the app defaults to `changeme`.

## Notes

- User photos are saved in `data/photos/`.
- Thumbnails are saved in `data/thumbs/`.
- Registration data is saved in `data/registrations.db`.
- The Excel export embeds consistent photo thumbnails directly on each attendee row.
