
import os
from pathlib import Path
from datetime import datetime
from zoneinfo import ZoneInfo
from taishin_sdk import TaishinSDK

# CERT_PATH = "/tmp/taishin_cert/taishin.pfx"
CERT_FOLDER_PATH = os.environ["CONTAINER_CERT_PATH"]

def main():
    TAISHIN_CERT_PATH = f"{CERT_FOLDER_PATH}/taishin.pfx"  # "/tmp/taishin_cert/taishin.pfx"
    if not Path(TAISHIN_CERT_PATH).is_file():
        raise FileNotFoundError("Certificate not found")

    sdk = TaishinSDK()

    # print("Connecting to Taishin Nova API... User ID: %s, Password: %s, Cert Password: %s" % (os.environ["TS_USER_ID"], os.environ["TS_PASSWORD"], os.environ["TS_CERT_PASSWORD"]))
    print("Connecting to Taishin Nova API...")
    accounts = sdk.login(
        os.environ["TS_USER_ID"],
        os.environ["TS_PASSWORD"],
        TAISHIN_CERT_PATH,    
        os.environ["TS_CERT_PASSWORD"],
    )

    if not accounts:
        raise RuntimeError("Login failed: no accounts returned")

    print("Taishin login successful!")
    print(f"Number of accounts: {len(accounts)}")

    for index, account in enumerate(accounts):
        print(f"\nTesting account index: {index}")

        try:
            sdk.init_realtime(account)
            print(f"Account {index}: Market data initialized!")
            break

        except RuntimeError as e:
            print(f"Account {index}: {e}")

    # # Get REST market data client
    # reststock = sdk.marketdata.rest_client.stock

    # Workaround for Taishin SDK 1.0.2
    # and fugle-marketdata 2.7.0 URL incompatibility

    rest_factory = sdk.marketdata.rest_client
    base_url = rest_factory.options["base_url"]
    print(f"Original REST URL: {base_url}")
    rest_factory.options["base_url"] = base_url.removesuffix("/v1.0")
    print("Corrected REST URL:", rest_factory.options["base_url"])
    reststock = rest_factory.stock

    # Query multiple stock symbols
    stock_symbol_list = ["2330", "2454", "2317", "2308"]

    stock_data = {}

    for stock_symbol in stock_symbol_list:
        print(f"Querying {stock_symbol}...")
        try:
            quote = reststock.intraday.quote(symbol=stock_symbol)
            stock_data[stock_symbol] = {
                "name": quote["name"],
                "date": quote["date"],
                "timestamp": datetime.fromtimestamp(quote["lastUpdated"] / 1_000_000, tz=ZoneInfo("Asia/Taipei")),
                "open": quote["openPrice"],
                "high": quote["highPrice"],
                "low": quote["lowPrice"],
                "close": quote["closePrice"],
                "price": quote["lastPrice"],
                "volume": quote["total"]["tradeVolume"],
                "provider": "taishin"
            }
            print(f"===== {stock_symbol} =====")
            print(stock_data[stock_symbol])
        except Exception as e:
            print(f"Failed to query {stock_symbol}: {e}")

    print("\n===== All Stock Data =====")
    print(stock_data)

    # quote = reststock.intraday.quote(symbol="2330")

    # print("===== TSMC (2330) =====")
    # print(quote)

    # # Query TSMC (2330)
    # print("Querying TSMC (2330)...")

    # quote = reststock.intraday.quote(symbol="2330")

    # print("===== TSMC Quote =====")
    # print(quote)


if __name__ == "__main__":
    main()
