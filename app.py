from flask import Flask, render_template, request
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
import os
from datetime import datetime

app = Flask(__name__)

# Instrument-specific configurations (file names + default lot size)
INSTRUMENTS = {
    'NIFTY': {
        'profit_loss_file': 'niftystraddletradingdata.xlsx',
        'support_res_file': 'niftysupportresistancedata.xlsx',
        'default_lot_size': 75,   # from Nifty app index.html/app.py[file:1][file:4]
        'label': 'Nifty'
    },
    'BANKNIFTY': {
        'profit_loss_file': 'bankniftystraddletradingdata.xlsx',
        'support_res_file': 'bankniftysupportresistancedata.xlsx',
        'default_lot_size': 35,   # from BankNifty app index.html/app.py[file:7][file:6]
        'label': 'Bank Nifty'
    },
    'SENSEX': {
        'profit_loss_file': 'sensexstraddletradingdata.xlsx',
        'support_res_file': 'sensexsupportresistancedata.xlsx',
        'default_lot_size': 20,   # from Sensex app index.html/app.py[file:3][file:8]
        'label': 'Sensex'
    }
}

def round_float(value, decimals=2):
    return round(float(value), decimals)

def ensure_profit_loss_workbook(filename):
    """Create PL workbook with summary headers if missing, then return wb."""
    if not os.path.exists(filename):
        wb = Workbook()
        ws = wb.active
        ws.title = "Trading Data"

        # Summary section (same structure as your existing files)[file:4][file:6][file:8]
        ws["A1"] = "Capital"
        ws["B1"] = 300000
        ws["A2"] = "Blocked Margin for 1 Lot"
        ws["B2"] = 250000
        ws["A3"] = "Stop Loss"
        ws["B3"] = "=B2*1.00"
        ws["A4"] = "Total Profit/Loss"
        ws["B4"] = "=SUM(V9:V100)"

        for cell in ["A1", "A2", "A3", "A4", "B1", "B2", "B3", "B4"]:
            ws[cell].font = Font(bold=True)

        # Headers row 8 (same as in original)[file:4][file:6][file:8]
        headers = [
            "Date", "Instrument", "Expiry Day", "Month", "Year", "Trading View",
            "Stop Loss", "Lot Size", "Stop Loss Points", "Spot", "Strike",
            "CE - Sell", "PE - Sell", "Total Points", "Stop Loss",
            "Next Leg Upper", "Next Leg Lower", "CE - Buy", "PE - Buy",
            "CE - Profit/Loss", "PE - Profit/Loss", "Day Profit/Loss"
        ]
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=8, column=col)
            cell.value = header
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        wb.save(filename)
    return load_workbook(filename)

def ensure_support_res_workbook(filename):
    """Create support/resistance workbook with headers if missing, then return wb."""
    if not os.path.exists(filename):
        wb = Workbook()
        ws = wb.active
        ws.title = "SupportResistance"

        # Combined header that works for Nifty / Bank Nifty / Sensex[file:2][file:5][file:9]
        headers = [
            "Date", "Instrument", "CE Premium", "PE Premium", "Spot",
            "Difference Premium", "Combined Premium", "Resistance", "Support"
        ]
        for col, header in enumerate(headers, start=1):
            cell = ws.cell(row=1, column=col)
            cell.value = header
            cell.font = Font(bold=True)
            cell.fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        wb.save(filename)
    return load_workbook(filename)

def append_profit_loss_row(date, instrument, expiry_day, month, year,
                           spot, strike, ce_sell, pe_sell, ce_buy, pe_buy,
                           lot_size, filename):
    wb = ensure_profit_loss_workbook(filename)
    ws = wb.active

    next_row = max(ws.max_row + 1, 9)

    margin = ws["B2"].value
    stop_loss_val = ws["B3"].value if isinstance(ws["B3"].value, (int, float)) else margin * 0.01

    stop_loss_points = stop_loss_val / lot_size if lot_size != 0 else 0
    total_points = ce_sell + pe_sell
    next_leg_upper = spot + total_points / 2
    next_leg_lower = spot - total_points / 2

    ce_pl = (ce_sell - ce_buy) * lot_size if ce_buy != 0 else 0
    pe_pl = (pe_sell - pe_buy) * lot_size if pe_buy != 0 else 0
    day_pl = ce_pl + pe_pl

    trading_view = (
        f"{instrument}{year}{month:02d}{expiry_day}C{strike} "
        f"{instrument}{year}{month:02d}{expiry_day}P{strike}"
    )

    row = [
        date, instrument, expiry_day, month, year, trading_view,
        stop_loss_val, lot_size, stop_loss_points, spot, strike,
        ce_sell, pe_sell, total_points, stop_loss_val,
        next_leg_upper, next_leg_lower, ce_buy, pe_buy,
        ce_pl, pe_pl, day_pl
    ]
    for col, val in enumerate(row, start=1):
        ws.cell(row=next_row, column=col, value=val)

    wb.save(filename)

    return {
        "tradingview": trading_view,
        "stoplosspoints": stop_loss_points,
        "totalpoints": total_points,
        "nextlegupper": next_leg_upper,
        "nextleglower": next_leg_lower,
        "ceprofitloss": ce_pl,
        "peprofitloss": pe_pl,
        "dayprofitloss": day_pl,
    }

def append_support_res_row(date, instrument, ce_premium, pe_premium, spot, filename):
    wb = ensure_support_res_workbook(filename)
    ws = wb.active

    next_row = ws.max_row + 1

    difference_premium = ce_premium - pe_premium
    combined_premium = (ce_premium + pe_premium) / 2.0
    resistance = spot + combined_premium
    support = spot - combined_premium

    row = [
        date, instrument, ce_premium, pe_premium, spot,
        difference_premium, combined_premium, resistance, support
    ]
    for col, val in enumerate(row, start=1):
        ws.cell(row=next_row, column=col, value=val)

    wb.save(filename)

    return {
        "cepremium": ce_premium,
        "pepremium": pe_premium,
        "niftyspot": spot,
        "diferencepremium": difference_premium,
        "combinedpremium": round_float(combined_premium, 2),
        "niftyresistance": round_float(resistance, 2),
        "niftysupport": round_float(support, 2),
    }

@app.route("/", methods=["GET", "POST"])
def index():
    instruments = list(INSTRUMENTS.keys())
    selected_instrument = request.form.get("instrument", "NIFTY")
    config = INSTRUMENTS.get(selected_instrument, INSTRUMENTS["NIFTY"])
    active_tab = "straddle"   # default tab
    result = None

    if request.method == "POST":
        tab = request.form.get("tab", "straddle")
        active_tab = tab

        try:
            date = request.form.get("date") or datetime.now().strftime("%Y-%m-%d")

            if tab == "straddle":
                expiry_day = int(request.form.get("expiryDay") or 30)
                month = int(request.form.get("month") or 12)
                year = int(request.form.get("year") or 25)
                spot = float(request.form.get("spot") or 0)
                strike = float(request.form.get("strike") or 0)
                ce_sell = float(request.form.get("ceSell") or 0)
                pe_sell = float(request.form.get("peSell") or 0)
                ce_buy = float(request.form.get("ceBuy") or 0)
                pe_buy = float(request.form.get("peBuy") or 0)
                lot_size = float(
                    request.form.get("lotSize") or config["default_lot_size"]
                )

                calc = append_profit_loss_row(
                    date, selected_instrument, expiry_day, month, year,
                    spot, strike, ce_sell, pe_sell, ce_buy, pe_buy,
                    lot_size, config["profit_loss_file"]
                )

                # Round numerics for display
                rounded_calc = {}
                for k, v in calc.items():
                    if isinstance(v, (int, float)):
                        rounded_calc[k] = round_float(v, 2)
                    else:
                        rounded_calc[k] = v

                result = {
                    "date": date,
                    "instrument": selected_instrument,
                    "expiryday": expiry_day,
                    "month": month,
                    "year": year,
                    "spot": spot,
                    "strike": strike,
                    "cesell": ce_sell,
                    "pesell": pe_sell,
                    "cebuy": ce_buy,
                    "pebuy": pe_buy,
                    "lotsize": lot_size,
                    **rounded_calc,
                    "success": True,
                    "mode": "straddle",
                }

            else:  # support / resistance
                ce_premium = float(request.form.get("cePremium") or 0)
                pe_premium = float(request.form.get("pePremium") or 0)
                spot_price = float(request.form.get("niftySpot") or 0)

                calc = append_support_res_row(
                    date, selected_instrument, ce_premium, pe_premium,
                    spot_price, config["support_res_file"]
                )

                result = {
                    "date": date,
                    "instrument": selected_instrument,
                    **calc,
                    "success": True,
                    "mode": "support",
                    "spot_label": f"{config['label']} Spot",
                    "res_label": f"{config['label']} Resistance",
                    "sup_label": f"{config['label']} Support",
                }

        except Exception as e:
            result = {
                "success": False,
                "error": str(e),
                "mode": active_tab,
            }

    return render_template(
        "index.html",
        result=result,
        instruments=instruments,
        selected_instrument=selected_instrument,
        config=config,
        active_tab=active_tab,
    )

if __name__ == "__main__":
    app.run(debug=True)
