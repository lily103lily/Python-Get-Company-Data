import pandas as pd
import requests
from openpyxl import load_workbook
from openpyxl.styles import numbers

# ✅ 讀取 Excel
file_path = r"D:\工商登記資料查詢\GetCompanyData.xlsx"
df = pd.read_excel(file_path)

# ✅ A欄統編清單（補0對齊8碼）
統編清單 = df.iloc[:, 0].astype(str).str.zfill(8)

# ✅ 建立結果清單
公司統編清單 = []
公司名稱清單 = []
公司狀態清單 = []
設立日期清單 = []
異動日期清單 = []
機關代號清單 = []

# ✅ 查詢每筆統編
for idx, 統編 in enumerate(統編清單):
    # === 商業登記查詢 ===
    print(f"🔍 查詢第 {idx + 1} 筆，共 {len(統編清單)} 筆：統編 {統編}")
    try:
        url = f"https://data.gcis.nat.gov.tw/od/data/api/426D5542-5F05-43EB-83F9-F1300F14E1F1?$format=json&$filter=President_No eq {統編}&$skip=0&$top=50"

        res = requests.get(url, timeout=5)
        data = res.json()

        if len(data) == 2:
            print(f"⚠️ 統編 {統編} 查到兩筆資料，資料有兩筆")
            公司統編清單.append("商業資料有兩筆")
            公司名稱清單.append("商業資料有兩筆")
            公司狀態清單.append("商業資料有兩筆")
            設立日期清單.append("商業資料有兩筆")
            異動日期清單.append("商業資料有兩筆")
            機關代號清單.append("商業資料有兩筆")
            continue

        if data:
            company = data[0]
            公司統編清單.append(company.get("President_No", "無資料"))
            公司名稱清單.append(company.get("Business_Name", "無資料"))
            公司狀態清單.append(company.get("Business_Current_Status_Desc", "無資料"))
            設立日期清單.append(company.get("Business_Setup_Approve_Date", "無資料"))
            異動日期清單.append(company.get("Business_Last_Change_Date", "無資料"))
            機關代號清單.append(company.get("Agency", "無資料"))
            continue

    except Exception as e:
        print(f"商業登記查詢錯誤：{e}")

    # === 公司登記查詢 ===
    try:
        url_b = f"https://data.gcis.nat.gov.tw/od/data/api/5F64D864-61CB-4D0D-8AD9-492047CC1EA6?$format=json&$filter=Business_Accounting_NO eq {統編}&$skip=0&$top=50"
        res_b = requests.get(url_b, timeout=5)
        data_b = res_b.json()

        if len(data_b) == 2:
            print(f"⚠️ 統編 {統編} 查到兩筆資料，資料有兩筆")
            公司統編清單.append("公司資料有兩筆")
            公司名稱清單.append("公司資料有兩筆")
            公司狀態清單.append("公司資料有兩筆")
            設立日期清單.append("公司資料有兩筆")
            異動日期清單.append("公司資料有兩筆")
            機關代號清單.append("公司資料有兩筆")
            continue

        if data_b:
            company = data_b[0]
            公司統編清單.append(company.get("Business_Accounting_NO", "無資料"))
            公司名稱清單.append(company.get("Company_Name", "無資料"))
            公司狀態清單.append(company.get("Company_Status_Desc", "無資料"))
            設立日期清單.append(company.get("Company_Setup_Date", "無資料"))
            異動日期清單.append(company.get("Change_Of_Approval_Data", "無資料"))
            機關代號清單.append(company.get("Register_Organization_Desc", "無資料"))
        else:
            公司統編清單.append("查無資料")
            公司名稱清單.append("查無資料")
            公司狀態清單.append("查無資料")
            設立日期清單.append("查無資料")
            異動日期清單.append("查無資料")
            機關代號清單.append("無資料")  # 這邊要設為"無資料"，才會進入補查

    except Exception as e:
        print(f"公司登記查詢錯誤：{e}")
        公司統編清單.append("查詢錯誤")
        公司名稱清單.append("查詢錯誤")
        公司狀態清單.append("查詢錯誤")
        設立日期清單.append("查詢錯誤")
        異動日期清單.append("查詢錯誤")
        機關代號清單.append("查詢錯誤")

# ✅ 加入欄位到 Excel（依序為 B, C, D欄）
df.insert(1, "公司統編", 公司統編清單)
df.insert(2, "公司名稱", 公司名稱清單)
df.insert(3, "公司狀態", 公司狀態清單)
df.insert(4, "設立日期", 設立日期清單)
df.insert(5, "異動日期", 異動日期清單)
df.insert(6, "機關代號", 機關代號清單)

# ✅ 🔁 第二輪補查異動日期（只針對異動日期為"無資料"的列）
for row in df.index:
    if df.at[row, "異動日期"] == "無資料":
        統編 = str(df.at[row, "公司統編"]).zfill(8)
        機關代號 = df.at[row, "機關代號"]

        # 確保機關代號格式正常
        if pd.notna(機關代號) and isinstance(機關代號, str) and 機關代號.strip() != "" and 機關代號 != "無資料":
            url_c = (
                "https://data.gcis.nat.gov.tw/od/data/api/"
                "7E6AFA72-AD6A-46D3-8681-ED77951D912D"
                f"?$format=json&$filter=President_No eq {統編} and Agency eq {機關代號}&$skip=0&$top=50"
            )
            try:
                res = requests.get(url_c, timeout=5)
                data = res.json()

                if data:
                    補異動日期 = data[0].get("Business_Last_Change_Date", "")
                    if 補異動日期:
                        df.at[row, "異動日期"] = 補異動日期
                        print(f"✅ 補查成功：{統編} + {機關代號} → {補異動日期}")
                    else:
                        print(f"❌ 補查無日期：{統編} + {機關代號}")
                else:
                    print(f"❌ 補查無資料：{統編} + {機關代號}")
            except Exception as e:
                print(f"補查 API 發生錯誤：{e}")

# ✅ 輸出為新 Excel 檔
# output_path = file_path.replace(".xlsx", "_查詢結果.xlsx")
# df.to_excel(output_path, index=False)
df.to_excel(file_path, index=False, engine="openpyxl")

print(f"✅ 查詢完成，儲存成功")
input("按下 Enter 結束程式...")
