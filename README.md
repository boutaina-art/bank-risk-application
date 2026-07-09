# 🏦 Bank Risk Management Dashboard

A web-based banking risk management application developed with **Flask**.  
The application enables bank administrators to manage users, analyze financial data from Excel files, and automatically generate risk reports with interactive visualizations.

---

## 📌 Features

### 👤 Authentication & User Management
- Secure administrator login
- User account creation and management
- Role-based access (Administrator / Employee)
- Password hashing using Werkzeug (Scrypt)

### 📊 Financial Data Analysis
- Import banking Excel datasets
- Automatic financial calculations
- Sector classification
- Risk indicator computation

### 📈 Automated Reporting
- Generate professional HTML reports
- Compare financial indicators across periods
- Interactive charts and visualizations
- Scenario-based analysis

### 📁 Excel Processing
- Read and process Excel files using OpenPyXL and Pandas
- Automatic generation of result files
- Export processed data

---

## 🛠 Technologies Used

- Python 3
- Flask
- Flask-SQLAlchemy
- SQLite
- Pandas
- OpenPyXL
- Matplotlib
- JWT Authentication
- HTML5
- CSS3
- Bootstrap 5

---

## 📂 Project Structure

```text
bank-risk-application/
│
├── app.py
├── analyse.py
├── rapport.py
├── requirements.txt
│
├── templates/
│   ├── index.html
│   ├── login.html
│   ├── dashboard.html
│   ├── rapport.html
│   └── ...
│
├── static/
│
├── instance/
│   └── admin_dashboard.db
│
└── uploads/
```

---

## 🚀 Installation

Clone the repository

```bash
git clone https://github.com/boutaina-art/bank-risk-application.git
```

Go to the project folder

```bash
cd bank-risk-application
```

Create a virtual environment

```bash
python -m venv venv
```

Activate it

### Windows

```bash
venv\Scripts\activate
```

### macOS / Linux

```bash
source venv/bin/activate
```

Install dependencies

```bash
pip install -r requirements.txt
```

Run the application

```bash
python app.py
```

The application will be available at

```
http://127.0.0.1:5000
```

---

## 📸 Screenshots

### Home Page

> Replace with your screenshot

![Home](images/home.png)

---

### Administrator Login

![Login](images/login.png)

---

### Admin Dashboard

![Dashboard](images/dashboard.png)

---

### Excel Processing

![Excel](images/excel.png)

---

### Risk Report

![Report](images/report.png)

---

## 🔐 Security

- Passwords are securely hashed using Werkzeug.
- Role-based authentication.
- JWT authentication for API access.
- SQLite database.

---

## 📊 Main Functionalities

- User authentication
- User management
- Excel analysis
- Financial risk assessment
- Automatic report generation
- Interactive dashboards

---

## 👩‍💻 Author

**Boutaina**

GitHub:
https://github.com/boutaina-art

---

## 📄 License

This project is developed for educational and research purposes.
