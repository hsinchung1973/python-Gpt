import requests
import urllib.parse
import pandas as pd

# 104 API URL
url = "https://www.104.com.tw/jobs/search/list"

# 使用者輸入中文/英文關鍵字
keyword = input("請輸入要找尋的工作資訊，例如：Python、媬姆、行政： ")

# keyword 進行 URL 編碼
keyword_encoded = urllib.parse.quote(keyword)

headers = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36",
    "Referer": f"https://www.104.com.tw/jobs/search/?keyword={keyword_encoded}",
    "Accept": "application/json"
}

params = {
    "keyword": keyword,
    "page": 1,
    "mode": "s",
    "jobsource": "index_s"
}
# 呼叫 104 API
response = requests.get(url, headers=headers, params=params)
data = response.json()

# 取出職缺資料
jobs = data.get("data", {}).get("list", [])

if not jobs:
    print("? 沒抓到資料，可能 API 參數需調整")
else:
    print(f"? 共獲取 {len(jobs)} 筆職缺\n")

# 建立 Excel 暫存 list
excel_rows = []

n = 1
for job in jobs:
    print("=" * 60)
    print("編號 :", n)

    company = job.get("custName", "無資料")
    job_name = job.get("jobName", "無資料")
    salary = job.get("salaryDesc", "無資料")
    area = job.get("jobAddrNoDesc", "無資料")
    job_link = f"https://www.104.com.tw/job/{job.get('jobNo')}"

    print("公司名稱 :", company)
    print("職務名稱 :", job_name)
    print("薪資 :", salary)
    print("地區 :", area)
    print("職缺連結 :", job_link)

    # append 一列到 Excel 內容
    excel_rows.append({
        "編號": n,
        "公司名稱": company,
        "職務名稱": job_name,
        "薪資": salary,
        "地區": area,
        "職缺連結": job_link
    })

    n += 1

# ? 轉成 DataFrame
df = pd.DataFrame(excel_rows)

# ? 寫入 Excel
df.to_excel("data.xlsx")

print("\n?? 已成功輸出到 data.xlsx！")