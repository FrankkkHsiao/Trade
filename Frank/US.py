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
from curl_cffi import requests

def get_hist_data():

    csv_path = 'usStock.csv'  
    stock_list = pd.read_csv(csv_path)
    tickers = stock_list['Symbol'].tolist()
    result = pd.DataFrame()
    session = requests.Session(impersonate="chrome")

    wb = openpyxl.load_workbook('usStrategy.xlsx')
    ws_1 = wb['1']
    existing_values  = [cell.value for cell in ws_1['A'] if cell.value is not None]
    now = datetime.datetime.now()

    for ticker in tickers:
        ticker = str(ticker)
        if '^' in ticker:
            # print("this one pass " + ticker)
            continue
        elif "/" in ticker:
            continue
        elif " " in ticker:
            continue

        # cur_symbol = '2388.TW'
        # cur_symbol = symbols['symbol'][i]
        # print("1------",ticker)
        try:
            data = yf.Ticker(ticker, session=session)
            # data = yf.Ticker('ABLLW')
            # df = data.history(period="6mo", auto_adjust=False, actions=False)
            df = data.history(period="1y")
            # df = data.history(start="2024-08-05", end="2025-02-06", auto_adjust=False, actions=False)
            # print(df)
        except Exception as e:
            print(e)
            # print(df)
            # print(ticker, "history has problem ")
            # df = None
            continue

        if(df.empty):
            # print(df.empty)
            # print("this one is empty " + ticker)
            continue
        else:
            try:
                meanVol = df['Volume'].tail(10).mean() / 1000
                volume_now = df['Volume'][-1] / 1000
                # #---------------EMA---------------
                df['ema5Close'] = ta.EMA(df["Close"], timeperiod=5)
                df['ema20Close'] = ta.EMA(df["Close"], timeperiod=20)
                df['ema40Close'] = ta.EMA(df["Close"], timeperiod=40)
                df['ema200Close'] = ta.EMA(df["Close"], timeperiod=200)

                highest30 = df['Close'][-20:-1].max()

                condit1 = meanVol >= 1000            
                # condit2 = df["Close"][-1] <= 220
                condit3 = df["Close"][-1] >= 20

                if meanVol > 0:
                    condit6 = volume_now / meanVol >= 1.739
                else:
                    condit6 = False

                    
                condit10 = df['Close'][-1] >= highest30
                condit14 = df['ema200Close'][-1] <= df['Close'][-1]
                condit15 = df['ema5Close'][-1] >= df['ema20Close'][-1]
                condit16 = abs(df['ema5Close'][-1] - df['ema20Close'][-1]) / df['ema5Close'][-1] <= 0.05
                condit17 = abs(df['Close'][-1] - df['ema200Close'][-1]) / df['Close'][-1] <= 0.35

                if (condit1 and condit3 and condit10 and condit6 and condit14 and condit15 and condit16 and condit17) :

                    if ticker not in existing_values :
                        print(ticker)
                        ws_1.append([ticker, now.strftime('%Y-%m-%d')])
                    else:
                        print(ticker , ' already exists in excel')

            except Exception as e:
                # print(e)
                # print(ticker, "has problem ")
                continue
    wb.save('usStrategy.xlsx')
    print("-------- finished --------")

#------------------------
get_hist_data()
