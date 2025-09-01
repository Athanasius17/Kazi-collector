To run this program successfully you will require:

1. Python

2. Python packages: - beautifulsoup4 
		    - openpyxl                Use: (pip install requests beautifulsoup4 openpyxl)

3. Update sender email credentials in EMAIL_CONFIG (scrape_jobs.py)
   
EMAIL_CONFIG = {
    'sender_email': 'kazicollector1@gmail.com',  # ← Your actual Gmail
    'sender_password': 'ivrt ijur oidt lfdf',    # ← Your app password
    'recipient_email': 'bscnrb220022@spu.ac.ke', # ← This gets overridden by GUI
    'smtp_server': 'smtp.gmail.com',
    'smtp_port': 587
}

4. Create Gmail App Password for that account
