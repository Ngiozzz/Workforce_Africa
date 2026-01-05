# Workforce Africa

> Automation scripts for workforce data processing and integrations
> Built with Python for secure and scalable task automation

---

## 🧠 Project Overview

Workforce Africa is a collection of automation scripts designed to help manage workforce-related workflows, including:

* Microsoft Graph API interactions (users, mail, teams)
* File processing and reporting
* SharePoint / data integration
* Custom business logic workflows

The goal is to centralize reusable automation in a structured, maintainable repository.

---

## 🚀 Features

* Domain-oriented script folders
* Secure credential handling (no secrets in GitHub)
* Environment-based configuration
* Modular and reusable code structure
* Ready for CI/CD and GitHub Actions

---

## 📁 Project Structure

```
├── domains/                # Domain folders for scripts
│   ├── graph/             # Microsoft Graph scripts
│   ├── sharepoint/        # SharePoint automation
│   └── finance/           # Finance related scripts
│
├── common/                 # Shared code (auth, config, logging)
├── config/                 # Settings templates
├── data/                   # Input data (ignored via .gitignore)
├── outputs/                # Generated outputs (ignored)
├── .env.example            # Environment variables template
├── .gitignore              # Git ignore rules
└── README.md               # This file
```

---

## 🛠️ Prerequisites

Before you begin, make sure you have:

* **Python 3.8+**
* A GitHub repository (this repo)
* Appropriate Azure AD credentials (for Graph API)
* Environment setup (see below)

---

## ⚙️ Configuration

1. Copy the example env file:

```bash
cp .env.example .env
```

2. Fill in your credentials in `.env`:

```env
GRAPH_TENANT_ID=
GRAPH_CLIENT_ID=
GRAPH_CLIENT_SECRET=
```

**Important:** Never commit your `.env` file — it is Git‑ignored.

---

## 📦 Install Dependencies

```bash
pip install -r requirements.txt
```

---

## ▶️ Usage

Run a script directly. Example:

```bash
python domains/graph/users/sync_users.py
```

Or as a Python module:

```bash
python -m domains.graph.mail.daily_report
```

Each domain folder may include its own README with instructions for specific scripts.

---

## 🧪 Environment & Secrets

This project uses **environment variables** for sensitive credentials. Set them locally or via CI/CD (e.g., GitHub Actions). See `.env.example` for the required keys.

---

## 📄 Contributing

Contributions are welcome! To contribute:

1. Fork the repo
2. Create a feature branch
3. Commit your changes
4. Open a Pull Request

Please follow repository guidelines for code style and testing.

---

## 📜 License

This project is open-source under the **MIT License**. See `LICENSE` for details.

---

## 📞 Contact

Created by **Ngiozzz – Workforce Africa Team**
Raise issues or feature requests directly on GitHub.
