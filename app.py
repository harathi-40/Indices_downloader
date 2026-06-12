import streamlit as st
import pandas as pd
import yfinance as yf
from io import BytesIO
from datetime import date

st.set_page_config(page_title="NIFTY Data Downloader", layout="wide")

st.title("NIFTY Historical Data Downloader")
st.markdown("Download historical NIFTY index data and export it to Excel or CSV.")

indices = {
    "Nifty Auto": "^CNXAUTO",
    "Nifty100 Equal Weight": None,
    "Nifty India Corporate Group Index - Aditya Birla Group": None,
    "Nifty 50": "^NSEI",
    "Nifty Bank": "^NSEBANK",
    "Nifty100 Low Volatility 30": "HDFCLOWVOL.NS",
    "Nifty Capital Markets": "0P0001TTT4.BO",
    "Nifty Next 50": "^NSMIDCP",
    "Nifty Cement": "NIFTY_CEMENT.NS",
    "Nifty 50 Arbitrage": None,
    "Nifty Commodities": "^CNXCMDT",
    "Nifty 100": "^CNX100",
    "Nifty Chemicals": "NIFTY_CHEMICALS.NS",
    "Nifty 50 Futures PR": None,
    "Nifty Conglomerate 50": None,
    "Nifty 200": "0P0001R21M.BO",
    "Nifty Financial Services": "FINIETF.NS",
    "Nifty 50 Futures TR": None,
    "Nifty Core Housing": None,
    "Nifty Total Market": "0P0001RNV2.BO",
    "Nifty Financial Services 25/50": None,
    "Nifty200 Momentum 30": "0P0001LMOA.BO",
    "Nifty CPSE": "NIFTY_CPSE.NS",
    "Nifty 500": "IND",
    "Nifty Financial Services Ex Bank": "FINIETF.NS",
    "Nifty200 Alpha 30": "NIFTY200_ALPHA_30.NS",
    "Nifty Energy": "^CNXENERGY",
    "Nifty500 Multicap 50:25:25": "MULTICAP.NS",
    "Nifty FMCG": "^CNXFMCG",
    "Nifty100 Alpha 30": "NIFTY100_ALPHA_30.NS",
    "Nifty EV & New Age Automotive": "EVIETF.NS",
    "Nifty500 LargeMidSmall Equal-Cap Weighted": None,
    "Nifty Healthcare": "NIFTY_HEALTHCARE.NS",
    "Nifty Alpha 50": "NIFTYALPHA50.NS",
    "Nifty Housing": "NIFTY_HOUSING.NS",
    "Nifty Midcap150": "0P0001Q0UW.BO",
    "Nifty IT": "^CNXIT",
    "Nifty Alpha Low Volatility 30": None,
    "Nifty100 ESG": "NIFTY100_ESG.NS",
    "Nifty Midcap 50": "^NSEMDCP50",
    "Nifty Media": "^CNXMEDIA",
    "Nifty Alpha Quality Low Volatility 30": None,
    "Nifty100 Enhanced ESG": None,
    "Nifty Midcap Select": None,
    "Nifty Metal": "^CNXMETAL",
    "Nifty Alpha Quality Value Low Volatility 30": None,
    "Nifty100 ESG Sector Leaders": None,
    "Nifty Midcap 100": "NIFTY_MIDCAP_100.NS",
    "Nifty Pharma": "^CNXPHARMA",
    "Nifty Dividend Opportunities 50": None,
    "Nifty India Consumption": "AXISCETF.NS",
    "Nifty Smallcap 500": "NIFTY_SMALLCAP_500.NS",
    "Nifty Private Bank": "SBIETFPB.NS",
    "Nifty Growth Sectors 15": "HDFCGROWTH.NS",
    "Nifty India Defence": "GROWWDEFNC.NS",
    "Nifty Smallcap 250": "SMALLCAP.NS",
    "Nifty PSU Bank": "^CNXPSUBANK",
    "Nifty High Beta 50": None,
    "Nifty India Digital": "TNIDETF.NS",
    "Nifty Smallcap 50": "0P0001OI4F.BO",
    "Nifty Realty": "^CNXREALTY",
    "Nifty Low Volatility 50": None,
    "Nifty India Infrastructure & Logistics": "INFRA.NS",
    "Nifty Smallcap 100": "SML100CASE.NS",
    "Nifty REITs & Realty": "NIFTY_REITS_REALTY.NS",
    "Nifty Top 10 Equal Weight": "TOP10ADD.NS",
    "Nifty India Internet": "INTERNET.NS",
    "Nifty Microcap 250": None,
    "Nifty Consumer Durables": None,
    "Nifty Top 15 Equal Weight": "TOP15IETF.NS",
    "Nifty India Manufacturing": "0P0001O957.BO",
    "Nifty LargeMidcap 250": None,
    "Nifty Oil and Gas": "NIFTY_OIL_AND_GAS.NS",
    "Nifty Top 20 Equal Weight": "TOP20.NS",
    "Nifty India New Age Consumption": "CONSUMER.NS",
    "Nifty MidSmallcap 400": "0P0001YAYS.BO",
    "Nifty500 Healthcare": None,
    "Nifty100 Quality 30": "HDFCQUAL.NS",
    "Nifty India Railways PSU": "GROWWRAIL.NS",
    "Nifty MidSmallcap400 50:50": None,
    "Nifty MidSmall Financial Services": None,
    "Nifty Midcap150 Momentum 50": "0P0001Q0UW.BO",
    "Nifty India Tourism": "MOTOUR.NS",
    "Nifty India FPI 150": None,
    "Nifty MidSmall Healthcare": None,
    "Nifty500 Flexicap Quality 30": "FLEXIADD.BO",
    "Nifty India Select 5 Corporate Groups (MAATR)": None,
    "Nifty MidSmall IT & Telecom": None,
    "Nifty500 Low Volatility 50": None,
    "Nifty Infrastructure": "INFRABEES.NS",
    "Nifty500 Momentum 50": None,
    "Nifty India Corporate Group Index - Mahindra Group": None,
    "Nifty500 Quality 50": "0P0001XBHJ.BO",
    "Nifty IPO": "NIFTY_IPO.NS",
    "Nifty500 Multifactor MQVLv 50": None,
    "Nifty Midcap Liquid 15": None,
    "Nifty Midcap150 Quality 50": None,
    "Nifty MidSmall India Consumption": None,
    "Nifty Smallcap250 Quality 50": None,
    "Nifty MNC": "^CNXMNC",
    "Nifty Total Market Momentum Quality 50": "AONETMMQ50.NS",
    "Nifty Mobility": "NIFTY_MOBILITY.NS",
    "Nifty500 Multicap Momentum Quality 50": "EMULTIMQ.NS",
    "Nifty PSE": "^CNXPSE",
    "Nifty MidSmallcap400 Momentum Quality 100": "MIDSMALL.NS",
    "Nifty REITs & InvITs": None,
    "Nifty Smallcap250 Momentum Quality 100": None,
    "Nifty Rural": "NIFTY_RURAL.NS",
    "Nifty Quality Low Volatility 30": None,
    "Nifty Non-Cyclical Consumer": None,
    "Nifty50 Dividend Points": None,
    "Nifty Services Sector": "MOSERVICE.NS",
    "Nifty50 Equal Weight": "SBINEQWETF.NS",
    "Nifty Shariah 25": "NIFTY_SHARIAH_25.NS",
    "Nifty50 USD": "NIFTY50_USD.NS",
    "Nifty India Corporate Group Index - Tata Group": None,
    "Nifty50 PR 1x Inverse": None,
    "Nifty India Corporate Group Index - Tata Group 25% Cap": None,
    "Nifty50 PR 2x Leverage": None,
    "Nifty Transportation & Logistics": None,
    "Nifty50 TR 1x Inverse": None,
    "Nifty100 Liquid 15": None,
    "Nifty50 TR 2x Leverage": None,
    "Nifty50 Shariah": "NIFTY50_SHARIAH.NS",
    "Nifty50 Value 20": "NV20.NS",
    "Nifty500 Shariah": "NIFTY500_SHARIAH.NS",
    "Nifty200 Value 30": "NIFTY200_VALUE_30.NS",
    "Nifty500 Multicap India Manufacturing 50:30:20": None,
    "Nifty500 Value 50": "NIFTY500_VALUE_50.NS",
    "Nifty500 Multicap Infrastructure 50:30:20": None,
    "Nifty500 Equal Weight": None,
    "Nifty SME Emerge": "NIFTY_SME_EMERGE.NS",
    "Nifty200 Quality 30": "0P0001TKQK.BO",
    "Nifty Waves": "NIFTY_WAVES.NS",
    "Nifty50 & Short Duration Debt – Dynamic P/B": None,
    "Nifty50 & Short Duration Debt – Dynamic P/E": None,
    "Nifty Equity Savings": None
}

col1, col2 = st.columns(2)
with col1:
    index_name = st.selectbox("Select Index", list(indices.keys()))
with col2:
    ticker = indices[index_name]

col3, col4 = st.columns(2)
with col3:
    start_date = st.date_input("Start Date", value=date(date.today().year - 1, date.today().month, date.today().day))
with col4:
    end_date = st.date_input("End Date", value=date.today())

if start_date > end_date:
    st.error("Start date cannot be after end date. Please choose a valid range.")
else:
    if st.button("Download Data"):
        if ticker is None:
            st.error("This index does not have a supported Yahoo Finance ticker code yet. Please choose another index.")
        else:
            with st.spinner("Fetching data from Yahoo Finance..."):
                df = yf.download(
                    ticker,
                    start=start_date,
                    end=end_date,
                    auto_adjust=True,
                    progress=False
                )

            if df.empty:
                st.error("No data found for the selected date range. Try a wider range or check the ticker.")
            else:
                df = df.resample('M').last()
                df.index.name = 'Date'
                df = df.reset_index()

                if isinstance(df.columns, pd.MultiIndex):
                    df.columns = ["_".join(filter(None, map(str, col))).strip() for col in df.columns.values]

                st.success(f"{len(df)} monthly records found for {index_name}")
                st.dataframe(df)

                st.subheader("Closing Price Chart")
                if "Close" in df.columns:
                    st.line_chart(df.set_index("Date")["Close"])
                else:
                    st.line_chart(df.set_index("Date")[df.columns.drop("Date")])

                output = BytesIO()
                with pd.ExcelWriter(output, engine="openpyxl") as writer:
                    df.to_excel(writer, sheet_name=index_name[:31], index=False)
                excel_data = output.getvalue()

                csv_data = df.to_csv(index=False).encode("utf-8")

                st.download_button(
                    label="Download Excel File",
                    data=excel_data,
                    file_name=f"{index_name.replace(' ', '_')}_Monthly_Data.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

                st.download_button(
                    label="Download CSV File",
                    data=csv_data,
                    file_name=f"{index_name.replace(' ', '_')}_Monthly_Data.csv",
                    mime="text/csv"
                )

                st.markdown("---")
                st.info("If data download fails, check your network connection and try again.")
