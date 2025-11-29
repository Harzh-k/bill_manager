AI Bill Manager (ProfitOS) 🚀

A comprehensive Financial Operating System for small businesses and freelancers. It combines AI-powered expense tracking with a professional Invoicing System to provide a real-time Profit & Loss Dashboard.

(Replace with real screenshot)

🌟 Features

1. Smart Expense Tracking (Money Out)

AI Extraction: Upload bills (Image/PDF) and let Google Gemini AI automatically extract Vendor, Date, Amount, and Tax Category.

Multi-Currency: Automatically detects foreign currencies (USD, EUR) and converts them to your home currency (INR) using live exchange rates.

Background Processing: Uses Celery & Redis to handle uploads asynchronously without freezing the UI.

2. Professional Invoicing (Money In)

Smart Form: Auto-saves customers for quick selection later.

PDF Generation: Creates professional, structured PDF invoices with your Business Logo and Digital Signature.

Status Tracking: Track invoices as "Draft", "Sent", or "Paid".

Quick Income: Log salary or cash income instantly without creating a full invoice.

3. Business Intelligence (The Dashboard)

Real-Time P&L: Instantly calculates Net Profit (Income - Expenses).

Visual Analytics: Monthly trend charts and category breakdowns.

Data Export: Export data to Excel (.xlsx) or Tally (.xml) for accounting.

🛠️ Tech Stack

Backend: Python (Flask)

Database: MySQL (SQLAlchemy ORM)

Async Queue: Redis + Celery

AI Engine: Google Gemini 1.5 Flash

Frontend: HTML5, Tailwind CSS, JavaScript (AJAX Polling)

Containerization: Docker & Docker Compose

🚀 Getting Started

Prerequisites

Docker Desktop installed and running.

1. Clone the Repository

git clone [https://github.com/YOUR_USERNAME/bill_manager.git](https://github.com/YOUR_USERNAME/bill_manager.git)
cd bill_manager


2. Set up Environment Variables

Create a .env file in the root directory:

# Database & Cache (Docker Service Names)
SQLALCHEMY_DATABASE_URI='mysql+pymysql://root:root@db/bill_manager'
CELERY_BROKER_URL='redis://redis:6379/0'
CELERY_RESULT_BACKEND='redis://redis:6379/0'

# Security
SECRET_KEY='your-super-secret-key-here'
SERVER_NAME='http://localhost:5000'

# APIs
GEMINI_API_KEY='your-google-gemini-key'
EXCHANGE_RATE_API_KEY='your-exchangerate-api-key'

# Email (Gmail App Password)
MAIL_USERNAME='your-email@gmail.com'
MAIL_PASSWORD='your-app-password'

# OAuth (Optional)
GOOGLE_OAUTH_CLIENT_ID=''
GOOGLE_OAUTH_CLIENT_SECRET=''
GITHUB_OAUTH_CLIENT_ID=''
GITHUB_OAUTH_CLIENT_SECRET=''


3. Run with Docker

This command builds the containers and starts Flask, MySQL, Redis, and Celery.

docker-compose up --build


Visit http://localhost:5000 in your browser.

⚡ First Run Setup

Since the database is fresh inside Docker, you need to initialize the tables.

Keep the docker terminal running.

Open a new terminal.

Run this command to create the database tables:

docker-compose exec web python -c "from app import app, db; app.app_context().push(); db.create_all(); print('Tables created!')"


📂 Project Structure

bill_manager/
├── app.py                # Main Flask Application (Routes & Models)
├── celery_app.py         # Celery Configuration
├── Dockerfile            # Docker Build Instructions
├── docker-compose.yml    # Service Orchestration
├── requirements.txt      # Python Dependencies
├── templates/            # HTML Templates (Jinja2)
│   ├── base.html         # Layout with Navbar/Sidebar
│   ├── dashboard.html    # Main Profit Dashboard
│   ├── invoices.html     # Invoice List
│   └── ...
└── uploads/              # Stores bill images/PDFs


🤝 Contributing

Fork the repository.

Create a feature branch (git checkout -b feature/AmazingFeature).

Commit your changes (git commit -m 'Add some AmazingFeature').

Push to the branch (git push origin feature/AmazingFeature).

Open a Pull Request.

📄 License

Distributed under the MIT License. See LICENSE for more information.