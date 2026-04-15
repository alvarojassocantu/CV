# Portfolio Pipeline

This repository contains the code for the Portfolio Pipeline, a tool designed to generate portfolio snapshots, compute risk metrics, and create NAV charts. The project is sanitized and ready for public sharing as part of a CV showcase.

## Features
- Fetches financial data from the FRED API.
- Computes Sharpe and Sortino ratios for portfolio performance.
- Generates NAV charts with institutional styling.
- Sends portfolio snapshots via email.

## Setup

### Prerequisites
- Python 3.13 or higher
- Required Python packages (see `requirements.txt` or install dependencies below)

### Environment Variables
The following environment variables must be set:

| Variable Name      | Description                                      |
|--------------------|--------------------------------------------------|
| `CREDENTIALS_PATH` | Path to the Google service account credentials.  |
| `LOG_PATH`         | Path to the log file.                            |
| `EMAIL_RECIPIENT`  | Email address to send portfolio snapshots.       |
| `SMTP_HOST`        | SMTP server host (e.g., `smtp.gmail.com`).       |
| `SMTP_PORT`        | SMTP server port (e.g., `587`).                  |
| `FRED_API_KEY`     | API key for accessing the FRED API.              |

### Installation
1. Clone the repository:
   ```bash
   git clone <repository-url>
   cd <repository-folder>
   ```

2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

3. Set the required environment variables in your system or use a `.env` file.

### Running the Code
To execute the pipeline, run:
```bash
python "Portafolio Extract Production Rev 7.py"
```

## Notes
- Ensure that `credentials.json` is properly configured and placed in the path specified by `CREDENTIALS_PATH`.
- Sensitive files like `credentials.json` should be added to `.gitignore` to prevent accidental uploads.

## License
This project is shared for educational and portfolio purposes. Please contact the author for permissions beyond personal use.

## Author
Álvaro Jasso Cantú