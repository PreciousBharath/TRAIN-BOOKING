# 🚆 RailBook India — Train Reservation System

A Flask-based train reservation web application built with Python, HTML, CSS, and Excel-backed data storage. The project demonstrates a complete train-booking flow, including train search, passenger details, booking records, and PNR lookup.

<p align="center">
  <strong>Train Search · Ticket Booking · PNR Status · Booking Management</strong>
</p>

## 📌 Project Overview

RailBook India provides a browser-based interface for exploring sample train routes and managing demo reservations. The Flask backend renders Jinja templates and reads/writes records using an Excel workbook through `openpyxl`.

> **Project/demo note:** This is an educational project with sample train data and local Excel storage. It is not connected to IRCTC or any live railway reservation system, and bookings do not create real train tickets.

## ✨ Features

- **Train search** — search sample services by source, destination, and journey date.
- **Account pages** — registration, login, and profile-related pages.
- **Passenger details** — enter passenger information as part of the booking flow.
- **Ticket booking** — create a demo booking with a generated 10-digit PNR.
- **PNR status lookup** — look up a booking using its PNR.
- **My Bookings** — review booking records and passenger details.
- **Cancellation flow** — mark a demo booking as cancelled.
- **Ticket view and print** — view ticket information and use the browser print action.
- **Responsive interface** — templates include styling intended to adapt to smaller screens.

## 🧰 Tech Stack

| Technology | Purpose |
| --- | --- |
| Python | Application logic |
| Flask | Web framework and routes |
| HTML / CSS / JavaScript | User interface and browser interactions |
| Jinja | Server-rendered templates |
| openpyxl | Read and write Excel workbook data |
| Microsoft Excel workbook (`.xlsx`) | Local demo data storage |

## 📁 Project Structure

```text
TRAIN-BOOKING/
├── TRAIN RESERVATION.docx
└── train_booking/
    ├── app.py
    ├── database.xlsx
    ├── requirements.txt
    └── templates/
        ├── base.html
        ├── index.html
        ├── login.html
        ├── register.html
        ├── booking.html
        ├── search_results.html
        ├── ticket.html
        ├── pnr_status.html
        ├── my_bookings.html
        └── profile.html
```

## ⚙️ Run Locally

### 1. Clone the repository

```bash
git clone https://github.com/PreciousBharath/TRAIN-BOOKING.git
cd TRAIN-BOOKING
```

### 2. Open the application folder

```bash
cd train_booking
```

### 3. Create and activate a virtual environment (recommended)

**Windows (PowerShell / Command Prompt):**

```bash
py -m venv .venv
.venv\Scripts\activate
```

**macOS / Linux:**

```bash
python3 -m venv .venv
source .venv/bin/activate
```

### 4. Install dependencies

```bash
python -m pip install -r requirements.txt
```

### 5. Start the application

```bash
python app.py
```

Open the local URL printed by Flask in your terminal (commonly `http://127.0.0.1:5000/`).

Stop the server with `Ctrl+C`.

## 🖼️ Screenshots

No application screenshot image files were present in the repository when this README was prepared, so no mock images are presented as real screenshots.

To add genuine screenshots:

1. Run the application locally and open the home page.
2. Capture the home/train-search page, search results, booking form, ticket view, and PNR status page.
3. Add the image files to a folder such as `screenshots/`.
4. Embed each image here using a relative path, for example:

```md
![Train search page](screenshots/train-search.png)
![Booking page](screenshots/booking.png)
![PNR status page](screenshots/pnr-status.png)
```

## 🗃️ Data Storage

The app uses `train_booking/database.xlsx` for demo users, train schedules, bookings, and passenger records. Keep a backup before testing operations that modify this workbook. This storage approach is intended for demonstration and small local exercises, not concurrent or production booking workloads.

## 🔐 Security & Production Notes

Before deploying or using real user data, improve the current demo implementation:

- Move the Flask secret key into an environment variable and rotate the hard-coded key.
- Store passwords using a secure password-hashing method instead of plain text.
- Add proper validation, authorization checks, and CSRF protection for state-changing forms.
- Replace Excel-based storage with a database suitable for concurrent access.
- Use a production WSGI server and HTTPS for deployment; Flask's built-in server is for local development.

## 👨‍💻 Author

**Bharath**  
GitHub: [@PreciousBharath](https://github.com/PreciousBharath)

## 📄 License

No license file was found in the repository at the time this README was created. Contact the repository owner before reusing or redistributing this project.

---

If you are exploring the project, start with `train_booking/app.py` and the templates in `train_booking/templates/`.
