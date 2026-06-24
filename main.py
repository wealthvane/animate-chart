import os
import sys

# 自動檢查並安裝缺少套件的防錯機制
required_packages = ["pandas", "yfinance", "openpyxl"]
missing_packages = []

for pkg in required_packages:
try:
__import__(pkg)
except ImportError:
missing_packages.append(pkg)

if missing_packages:
print(f"偵測到未安裝必要套件 {missing_packages}，正在自動安裝...")
import subprocess
try:
subprocess.check_call([sys.executable, "-m", "pip", "install", *missing_packages])
print("套件安裝成功！\n")
except Exception as e:
print(f"自動安裝套件失敗，請手動執行: pip install {' '.join(missing_packages)}")
print(f"錯誤訊息: {e}")
sys.exit(1)

# 套件確認安全後，正式匯入
import pandas as pd
import yfinance as yf

def main():
# 1. 設定要抓取的台股代碼（大盤、元大正2、富邦正2）
tickers = ["0050.TW", "00631L.TW", "00663L.TW"]

print("🚀 正在用最新版語法下載 Yahoo Finance 數據...")
# group_by='ticker' 確保多檔標的資料分流，auto_adjust=False 鎖定最精準的還原收盤價 (Adj Close)
df = yf.download(tickers, start="2022-01-01", group_by='ticker', auto_adjust=False)

# 2. 建立乾淨的 DataFrame 存放還原收盤價
print("📊 正在進行資料清洗與還原價格提取...")
final_df = pd.DataFrame()
final_df["元大台灣50(0050)"] = df["0050.TW"]["Adj Close"]
final_df["元大台灣50正2(00631L)"] = df["00631L.TW"]["Adj Close"]
final_df["富邦臺灣加權正2(00663L)"] = df["00663L.TW"]["Adj Close"]

# 3. 剔除因台股休市或資料時間差產生的空值（確保連續性）
final_df = final_df.dropna()

if final_df.empty:
print("❌ 錯誤：未抓取到有效數據，請檢查網路連線或 Yahoo Finance 狀態。")
return

# 4. 計算「每日報酬率 (%)」
final_df["0050每日報酬率(%)"] = final_df["元大台灣50(0050)"].pct_change() * 100
final_df["00631L每日報酬率(%)"] = final_df["元大台灣50正2(00631L)"].pct_change() * 100
final_df["00663L每日報酬率(%)"] = final_df["富邦臺灣加權正2(00663L)"].pct_change() * 100

# 5. 計算「累積報酬率 (%)」
# 公式：(當期價格 / 2022年初初始價格 - 1) * 100
final_df["0050累積報酬率(%)"] = (final_df["元大台灣50(0050)"] / final_df["元大台灣50(0050)"].iloc[0] - 1) * 100
final_df["00631L累積報酬率(%)"] = (final_df["元大台灣50正2(00631L)"] / final_df["元大台灣50正2(00631L)"].iloc[0] - 1) * 100
final_df["00663L累積報酬率(%)"] = (final_df["富邦臺灣加權正2(00663L)"] / final_df["富邦臺灣加權正2(00663L)"].iloc[0] - 1) * 100

# 6. 計算「累積資產價值（假設初始投資 100 萬）」
# 公式：(當期價格 / 2022年初初始價格) * 1,000,000
initial_capital = 1000000
final_df["0050資產價值(元)"] = (final_df["元大台灣50(0050)"] / final_df["元大台灣50(0050)"].iloc[0]) * initial_capital
final_df["00631L資產價值(元)"] = (final_df["元大台灣50正2(00631L)"] / final_df["元大台灣50正2(00631L)"].iloc[0]) * initial_capital
final_df["00663L資產價值(元)"] = (final_df["富邦臺灣加權正2(00663L)"] / final_df["富邦臺灣加權正2(00663L)"].iloc[0]) * initial_capital

# 7. 重設索引，將 Date 轉換為標準欄位
output_df = final_df.reset_index()
output_df.rename(columns={'Date': '日期(Date)'}, inplace=True)

# 8. 導出為 Excel 檔案
file_name = "ETF_報酬率分析_2022至今.xlsx"

try:
output_df.to_excel(file_name, index=False)
print(f"\n✨【成功執行】資料計算完成！")
print(f"📁 已產生 Excel 檔案：{os.path.abspath(file_name)}")
except Exception as e:
print(f"❌ 導出 Excel 時發生錯誤: {e}")

if __name__ == "__main__":
main()
