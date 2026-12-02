from datetime import datetime, timedelta
import requests

headers = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"
        " (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Referer": "https://www.bseindia.com/markets/marketinfo/bhavcopy",
}

for days_back in range(1, 8):
  date_str = (datetime.now() - timedelta(days=days_back)).strftime("%Y%m%d")
  url = f"https://www.bseindia.com/download/BhavCopy/Equity/BhavCopy_BSE_CM_0_0_0_{date_str}_F_0000.CSV"

  res = requests.get(url, headers=headers, timeout=30)
  print(f"Checked {date_str} -> HTTP {res.status_code}")

  if res.status_code == 200 and "ISIN" in res.text[:500]:
    with open("bse_latest.csv", "w", encoding="utf-8") as f:
      f.write(res.text)
    print(f"Saved BSE Bhavcopy for {date_str} as bse_latest.csv")
    break
