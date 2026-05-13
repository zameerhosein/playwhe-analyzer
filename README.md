Play Whe Analyzer

A desktop app for browsing and analyzing NLCB Play Whe results from 1994 to 2026. Built with Python.


What it does

Search through all draws by number, draw time, or date range
See which numbers come up the most with a frequency chart
Check hot and cold numbers based on recent draws
Track how long it has been since each number last came up


Files

playwhe_app.py - the main app
scrape_playwhe.py - scraper used to pull the data from nlcbplaywhelotto.com
playwhe_results.xlsx - all draw results from 1994 to 2026


How to run the app

Install Python from python.org if you dont have it

Install the required libraries by running this in your terminal
pip install customtkinter matplotlib openpyxl

Then run
python playwhe_app.py

Make sure playwhe_results_fixed.xlsx is in the same folder as the script or it wont load anything


How to run the scraper

If you want to pull fresh data yourself install these first
pip install selenium webdriver-manager openpyxl beautifulsoup4

Then run
python scrape_playwhe.py

It will open a browser in the background and go through each month from 1994 to now. Takes about 30 to 40 minutes for the full run. You can also do a specific range like this
python scrape_playwhe.py --from-year 2024 --to-year 2026


Download the exe

If you just want to run the app without installing Python you can download the exe and the data file here:
https://drive.google.com/file/d/1PxiGiyStBvcLUSOeI5BxGjXnSgnk-Nyr/view?usp=sharing

Just put both files in the same folder and run the exe. Windows might show a warning the first time, click More info then Run anyway.

Data sourced from nlcbplaywhelotto.com
