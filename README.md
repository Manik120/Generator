# Mahavira Offer Letter Generator

A Streamlit application that generates appointment letters in bulk from an Excel candidate list and a Word (.docx) template.

## Run locally

```bash
python -m venv .venv
# Windows:
.venv\\Scripts\\activate
# macOS/Linux:
source .venv/bin/activate

pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud

1. Create a GitHub repository and upload `app.py`, `requirements.txt`, and this README.
2. Do **not** upload the real `candidates.xlsx` file. It contains candidate information.
3. Keep your approved `template.docx` private too if it contains confidential company material; upload it through the app when using the app.
4. On https://share.streamlit.io/ choose **Create app**, select the repository, branch, and `app.py`.
5. Deploy. Streamlit will provide a public `*.streamlit.app` URL.
6. Open the URL and upload the Excel file and Word template to generate the ZIP.

## Required Excel columns

`Name`, `Position`, `Reporting`, `Salary`, `Joining_Date`

`Salary` is treated as monthly salary. Annual CTC is calculated as monthly salary × 12.

## Salary breakup

The app follows the formulas in the supplied notebook:
- Basic: 50% of monthly salary
- DA: 15%
- HRA: 15%
- Employer EPFO: 12% of (Basic + DA)
- Special Allowance: remaining amount
- Performance Bonus: 0
- Total Gross Salary: monthly salary

Review this salary structure and the appointment-letter terms before issuing generated letters.
