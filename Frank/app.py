import requests
import pandas as pd
import datetime
import yfinance as yf
import ffn
import talib.abstract as ta
import numpy as np  # noqa
from sklearn.cluster import KMeans
import time 
import openpyxl
import os
from curl_cffi import requests

stock_list_file = 'twStock.xlsx'

def get_hist_data():
    if os.path.exists(stock_list_file):
        print(f"讀取現有股票清單: {stock_list_file}...")
        symbols = pd.read_excel(stock_list_file)
    else:
        print("股票清單檔案不存在，開始從證交所下載...")
        try:
            res = requests.get("https://isin.twse.com.tw/isin/class_main.jsp?owncode=&stockname=&isincode=&market=1&issuetype=1&industry_code=&Page=1&chklike=Y")
            sTW = pd.read_html(res.text)[0]
            sTW = sTW[2][1:] + '.TW'
            
            resO = requests.get("https://isin.twse.com.tw/isin/class_main.jsp?owncode=&stockname=&isincode=&market=2&issuetype=4&industry_code=&Page=1&chklike=Y")
            sTWO = pd.read_html(resO.text)[0]
            sTWO = sTWO[2][1:] + '.TWO'

            symbols = pd.concat([sTW, sTWO])
            symbols = symbols.to_frame()
            symbols.rename(columns = {2:'symbol'}, inplace = True)
            
            # 重設索引
            newIndex = pd.Index([i for i in range(0, len(symbols))])
            symbols = symbols.set_index(newIndex)
            
            # 儲存到 Excel
            symbols.to_excel(stock_list_file, index=False)
            print(f"已下載並儲存股票清單至 {stock_list_file}")
            
        except Exception as e:
            print(f"下載股票清單失敗: {e}")
            return # 如果下載失敗就中止程式
    # --- 修改結束 ---

    result = pd.DataFrame()
    session = requests.Session(impersonate="chrome")

    # 確保 strategy.xlsx 存在，如果不存在建議先建立或加入錯誤處理
    try:
        wb = openpyxl.load_workbook('strategy.xlsx')
    except FileNotFoundError:
        # 如果檔案不存在，創建一個新的
        wb = openpyxl.Workbook()
        wb.active.title = '1'
        wb.save('strategy.xlsx')
        wb = openpyxl.load_workbook('strategy.xlsx')

    ws_1 = wb['1']
    existing_values  = [cell.value for cell in ws_1['A'] if cell.value is not None]
    now = datetime.datetime.now()

    print(f"開始掃描 {len(symbols)} 檔股票...")

    for i in range(len(symbols)):
        # print(symbols['symbol'][i])
        # cur_symbol = '2388.TW'
        cur_symbol = str(symbols['symbol'][i])
        # df = data.history(period="6mo", auto_adjust=False, actions=False)
        try:
            data = yf.Ticker(cur_symbol, session=session)
            # df = data.history(period="6mo")
            df = data.history(period="1y")
            # print(cur_symbol, "success")
        except Exception as e:
            print(e)
            print(cur_symbol, "get history error")
            continue

        if(df.empty):
            # print(df.empty)
            # print("this one is empty " + cur_symbol)
            continue
        else:
            # To retrieve the stock selections from the previous days 
            # if len(df) > 1:
            #     df = df.iloc[:-4] 
            # else:
            #     continue 
            ###### end

            try:
                meanVol = df['Volume'].tail(10).mean() / 1000
                volume_now = df['Volume'][-1] / 1000
                # #---------------EMA---------------
                df['ema5Close'] = ta.EMA(df["Close"], timeperiod=5)
                df['ema20Close'] = ta.EMA(df["Close"], timeperiod=20)
                df['ema40Close'] = ta.EMA(df["Close"], timeperiod=40)
                df['ema200Close'] = ta.EMA(df["Close"], timeperiod=200)

                highest30 = df['Close'][-20:-1].max() # -39

                condit1 = meanVol >= 400            
                condit2 = df["Close"][-1] <= 220
                condit3 = df["Close"][-1] >= 15

                if meanVol > 0:
                    condit6 = volume_now / meanVol >= 1.739
                else:
                    condit6 = False

                    
                condit10 = df['Close'][-1] >= highest30
                condit14 = df['ema200Close'][-1] <= df['Close'][-1]
                condit15 = df['ema5Close'][-1] >= df['ema20Close'][-1]
                condit16 = abs(df['ema5Close'][-1] - df['ema20Close'][-1]) / df['ema5Close'][-1] <= 0.05    # 0.1
                condit17 = abs(df['Close'][-1] - df['ema200Close'][-1]) / df['Close'][-1] <= 0.35

                if (condit1 and condit2 and condit3 and condit10 and condit6 and condit14 and condit15 and condit16 and condit17) :
                    clean_symbol = cur_symbol.replace(".TW", "").replace("O", "")

                    if clean_symbol not in existing_values :
                        print(clean_symbol)
                        ws_1.append([clean_symbol, now.strftime('%Y-%m-%d')])
                    else:
                        print(clean_symbol , ' already exists in excel')

            except Exception as e:
                # print(e)
                # print(cur_symbol, "has problem ")
                continue

    wb.save('strategy.xlsx')
    print("-------- finished --------")
#----------------------
get_hist_data()

#----------------------
# 1.突破近40日新高
# 2.成交量大於近10日平均量1.739倍以上
# 3.ema5與ema20距離小於10%
# 4.股價位於ema200之上且距離小於20%