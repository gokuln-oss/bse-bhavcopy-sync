from datetime import datetime, timedelta
import io
import zipfile
from zoneinfo import ZoneInfo
import requests

IST = ZoneInfo("Asia/Kolkata")
now_ist = datetime.now(IST)

headers = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        " (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "*/*",
    "Accept-Language": "en-US,en;q=0.9",
}

# 1. Fetch BSE Equity UDiFF CSV (checks today first via days_back = 0)
for days_back in range(0, 8):
  date_str = (now_ist - timedelta(days=days_back)).strftime("%Y%m%d")
  bse_url = f"https://www.bseindia.com/download/BhavCopy/Equity/BhavCopy_BSE_CM_0_0_0_{date_str}_F_0000.CSV"
  res = requests.get(
      bse_url,
      headers={
          **headers,
          "Referer": "https://www.bseindia.com/markets/marketinfo/bhavcopy",
      },
      timeout=30,
  )
  if res.status_code == 200 and "ISIN" in res.text[:500]:
    with open("bse_latest.csv", "w", encoding="utf-8") as f:
      f.write(res.text)
    print(f"Saved BSE Bhavcopy for {date_str}")
    break

# 2. Fetch & Unzip NSE CM-UDiFF Common Bhavcopy (checks today first)
session = requests.Session()
session.headers.update(headers)
try:
  session.get("https://www.nseindia.com/all-reports", timeout=15)
except Exception:
  pass

for days_back in range(0, 8):
  date_str = (now_ist - timedelta(days=days_back)).strftime("%Y%m%d")
  nse_url = f"https://nsearchives.nseindia.com/content/cm/BhavCopy_NSE_CM_0_0_0_{date_str}_F_0000.csv.zip"
  res = session.get(
      nse_url,
      headers={"Referer": "https://www.nseindia.com/all-reports"},
      timeout=30,
  )
  if res.status_code == 200 and zipfile.is_zipfile(io.BytesIO(res.content)):
    with zipfile.ZipFile(io.BytesIO(res.content)) as z:
      csv_text = z.read(z.namelist()[0]).decode("utf-8")
      if "ISIN" in csv_text[:500]:
        with open("nse_latest.csv", "w", encoding="utf-8") as f:
          f.write(csv_text)
        print(f"Saved NSE Bhavcopy for {date_str}")
        break
