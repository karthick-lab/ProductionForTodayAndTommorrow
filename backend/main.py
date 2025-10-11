import tkinter as tk
from tkinter import scrolledtext
import pandas as pd
import requests
from datetime import datetime
import pyttsx3

# 🔑 WeatherAPI key
WEATHER_API_KEY = "69e9000c091d43f28f8162218250510"

# 📍 Excel path
EXCEL_PATH = "C:/Users/admin/Desktop/tracker/Business Sales Tracker.xlsx"

# 🎙️ Voice engine
engine = pyttsx3.init()
def speak(text):
    engine.setProperty('rate', 140)
    engine.say(text)
    engine.runAndWait()

def clean_coord(coord_str):
    # Remove degree symbol and directional suffix
    return float(str(coord_str).replace("°", "").replace("N", "").replace("S", "-").replace("E", "").replace("W", "-").strip())

def load_location_mapping():
    df_map = pd.read_excel(EXCEL_PATH, sheet_name="Branch Mapping")
    df_map.columns = [str(c).strip().lower().replace(" ", "_") for c in df_map.columns]
    required = {"pincode", "city", "latitude", "longitude"}
    if not required.issubset(df_map.columns):
        raise ValueError(f"Missing columns in Excel: {required - set(df_map.columns)}")

    return {
        str(row["pincode"]): (
            row["city"],
            clean_coord(row["latitude"]),
            clean_coord(row["longitude"])
        )
        for _, row in df_map.iterrows()
    }

# 🌦️ Fetch daily weather summary
def get_weather_summary(lat, lon):
    try:
        url = f"https://api.weatherapi.com/v1/forecast.json?key={WEATHER_API_KEY}&q={lat},{lon}&days=2"
        res = requests.get(url, timeout=10).json()
        if "forecast" not in res or "forecastday" not in res["forecast"]:
            raise ValueError(f"Missing forecast data for {lat},{lon}: {res.get('error', res)}")

        today = res["forecast"]["forecastday"][0]
        tomorrow = res["forecast"]["forecastday"][1]

        today_avg = today["day"]["avgtemp_c"]
        tomorrow_avg = tomorrow["day"]["avgtemp_c"]
        today_condition = today["day"]["condition"]["text"]
        tomorrow_condition = tomorrow["day"]["condition"]["text"]

        raw_today = f"{lat},{lon} → {today_condition}, {today_avg}°C"
        raw_tomorrow = f"{lat},{lon} → {tomorrow_condition}, {tomorrow_avg}°C"

        def classify_day(text):
            text = text.lower()
            if "thunder" in text:
                return "Thunderstorm"
            elif "rain" in text or "drizzle" in text:
                return "Rainy Day"
            else:
                return "Normal Day"

        today_type = classify_day(today_condition)
        tomorrow_type = classify_day(tomorrow_condition)

        return raw_today, raw_tomorrow, today_type, tomorrow_type, today_avg, tomorrow_avg

    except Exception as e:
        print(f"❌ Weather summary failed for {lat},{lon}: {e}")
        return "Unknown", "Unknown", "Normal Day", "Normal Day", 0, 0

# ⏱️ Fetch hourly weather
def get_hourly_weather(lat, lon):
    try:
        url = f"https://api.weatherapi.com/v1/forecast.json?key={WEATHER_API_KEY}&q={lat},{lon}&days=1"
        res = requests.get(url, timeout=10).json()
        if "forecast" not in res or "forecastday" not in res["forecast"]:
            raise ValueError(f"Missing hourly data for {lat},{lon}: {res.get('error', res)}")

        hourly = res["forecast"]["forecastday"][0]["hour"]

        report = []
        for hour_data in hourly:
            hour = datetime.fromisoformat(hour_data["time"]).hour
            if 10 <= hour <= 22:
                time_str = datetime.fromisoformat(hour_data["time"]).strftime("%H:%M")
                temp = hour_data["temp_c"]
                desc = hour_data["condition"]["text"]
                report.append((time_str, temp, 0, desc))

        return report

    except Exception as e:
        print(f"❌ Hourly weather fetch failed for {lat},{lon}: {e}")
        return []


def get_weather_summary_open_meteo(lat, lon):
    try:
        url = (
            f"https://api.open-meteo.com/v1/forecast?"
            f"latitude={lat}&longitude={lon}&daily=temperature_2m_max,temperature_2m_min,weathercode"
            f"&timezone=auto"
        )
        res = requests.get(url, timeout=10).json()
        if "daily" not in res or "weathercode" not in res["daily"]:
            raise ValueError(f"Missing daily forecast for {lat},{lon}: {res}")

        daily = res["daily"]
        today_avg = (daily["temperature_2m_max"][0] + daily["temperature_2m_min"][0]) / 2
        tomorrow_avg = (daily["temperature_2m_max"][1] + daily["temperature_2m_min"][1]) / 2

        def decode_weather(code):
            if code in [95, 96, 99]:
                return "Thunderstorm"
            elif code in [51, 53, 55, 61, 63, 65, 80, 81, 82]:
                return "Rainy Day"
            else:
                return "Normal Day"

        today_type = decode_weather(daily["weathercode"][0])
        tomorrow_type = decode_weather(daily["weathercode"][1])

        raw_today = f"{lat},{lon} → {today_type}, {today_avg:.1f}°C"
        raw_tomorrow = f"{lat},{lon} → {tomorrow_type}, {tomorrow_avg:.1f}°C"

        return raw_today, raw_tomorrow, today_type, tomorrow_type, today_avg, tomorrow_avg

    except Exception as e:
        print(f"❌ Open-Meteo summary failed for {lat},{lon}: {e}")
        return "Unknown", "Unknown", "Normal Day", "Normal Day", 0, 0



def get_hourly_weather_open_meteo(lat, lon):
    try:
        url = (
            f"https://api.open-meteo.com/v1/forecast?"
            f"latitude={lat}&longitude={lon}&hourly=temperature_2m,weathercode"
            f"&timezone=auto"
        )
        res = requests.get(url, timeout=10).json()
        if "hourly" not in res or "temperature_2m" not in res["hourly"]:
            raise ValueError(f"Missing hourly forecast for {lat},{lon}: {res}")

        hourly = res["hourly"]
        times = hourly["time"]
        temps = hourly["temperature_2m"]
        codes = hourly["weathercode"]

        def decode(code):
            if code in [95, 96, 99]:
                return "Thunderstorm"
            elif code in [51, 53, 55, 61, 63, 65, 80, 81, 82]:
                return "Rain"
            elif code in [1, 2]:
                return "Clear sky"
            elif code in [3]:
                return "Overcast"
            else:
                return "Cloudy"

        report = []
        for t, temp, code in zip(times, temps, codes):
            hour = datetime.fromisoformat(t).hour
            if 10 <= hour <= 22:
                time_str = datetime.fromisoformat(t).strftime("%H:%M")
                desc = decode(code)
                report.append((time_str, temp, 0, desc))

        return report

    except Exception as e:
        print(f"❌ Open-Meteo hourly fetch failed for {lat},{lon}: {e}")
        return []

# 📊 Weather-based scaling factor
def get_weather_scaling_factor(hourly_report):
    weather_weights = {
        "Clear sky": 1.0, "Mainly clear": 0.95, "Partly cloudy": 0.9, "Overcast": 0.8,
        "Fog": 0.7, "Light drizzle": 0.6, "Moderate drizzle": 0.5,
        "Slight rain": 0.5, "Moderate rain": 0.4, "Heavy rain": 0.3,
        "Thunderstorm": 0.2, "Thunderstorm with slight hail": 0.2, "Thunderstorm with heavy hail": 0.1
    }

    weights = []
    for hour, temp, code, desc in hourly_report:
        weight = weather_weights.get(desc, 0.7)
        weights.append(weight)

    return sum(weights) / len(weights) if weights else 1.0




def get_holiday_status(branch_name):
    try:
        # Extract city from branch name
        city = branch_name.split("-")[0].strip()
        sheet_name = f"{city} Holiday"

        # Read holiday sheet
        df_holiday = pd.read_excel(EXCEL_PATH, sheet_name=sheet_name)
        df_holiday.columns = [str(c).strip().lower().replace(" ", "_") for c in df_holiday.columns]

        if "date" not in df_holiday.columns:
            raise ValueError(f"Missing 'Date' column in sheet: {sheet_name}")

        df_holiday["date"] = pd.to_datetime(df_holiday["date"], errors="coerce", dayfirst=True)
        df_holiday = df_holiday[df_holiday["date"].notna()]

        today = pd.Timestamp(datetime.now().date())
        tomorrow = today + pd.Timedelta(days=1)

        today_is_holiday = today in df_holiday["date"].values
        tomorrow_is_holiday = tomorrow in df_holiday["date"].values

        long_week_ahead = False
        if tomorrow_is_holiday:
            weekday = tomorrow.day_name().lower()
            if weekday in ["thursday", "friday", "monday", "tuesday"]:
                long_week_ahead = True

        return {
            "today_is_holiday": today_is_holiday,
            "tomorrow_is_holiday": tomorrow_is_holiday,
            "long_week_ahead": long_week_ahead
        }

    except Exception as e:
        print(f"⚠️ Holiday check failed for {branch_name}: {e}")
        return {
            "today_is_holiday": False,
            "tomorrow_is_holiday": False,
            "long_week_ahead": False
        }


import re

def analyze_sales():
    output.delete(1.0, tk.END)
    output.insert(tk.END, "🔍 Starting sales analysis...\n\n")

    try:
        location_map = load_location_mapping()
        df = pd.read_excel(EXCEL_PATH, sheet_name="Historical Sales Data")
        df.columns = [str(c).strip().lower().replace(" ", "_").replace(".", "_") for c in df.columns]
        df = df.loc[:, df.columns.notna()]
        df = df[[col for col in df.columns if not col.startswith("unnamed")]]

        required = ["branch", "day", "nature_of_the_day", "date_1"]
        for col in required:
            if col not in df.columns:
                raise ValueError(f"Missing required column: '{col}'")

        df["date"] = pd.to_datetime(df["date_1"], errors="coerce")
        df = df[df["date"].notna()]
        df["day"] = df["day"].str.strip().str.lower()
        df["nature_of_the_day"] = df["nature_of_the_day"].str.strip().str.lower()

        branches = df["branch"].dropna().unique()
        output.insert(tk.END, f"✅ Loaded Excel file with {len(df)} rows.\n")
        output.insert(tk.END, f"📦 Branches found: {list(branches)}\n\n")

        product_columns = [col for col in df.columns if col not in required + ["date"]]
        if not product_columns:
            output.insert(tk.END, "⚠️ No valid product columns found. Skipping analysis.\n")
            return

        today_name = datetime.now().strftime("%A").lower()
        tomorrow_name = (datetime.now() + pd.Timedelta(days=1)).strftime("%A").lower()

        for branch in branches:
            pincode = branch.split("-")[-1].strip()
            if pincode not in location_map:
                output.insert(tk.END, f"⚠️ Pincode {pincode} not found in mapping.\n\n")
                continue

            city, lat, lon = location_map[pincode]

            # 🌦️ WeatherAPI
            raw_today_wapi, raw_tomorrow_wapi, today_type_wapi, tomorrow_type_wapi, _, _ = get_weather_summary(lat, lon)
            hourly_wapi = get_hourly_weather(lat, lon)

            # 🌤️ Open-Meteo
            raw_today_meteo, raw_tomorrow_meteo, today_type_meteo, tomorrow_type_meteo, _, _ = get_weather_summary_open_meteo(lat, lon)
            hourly_meteo = get_hourly_weather_open_meteo(lat, lon)

            # 🚫 Skip if both sources failed
            if ("unknown" in raw_today_wapi.lower() and "unknown" in raw_today_meteo.lower()) or (not hourly_wapi and not hourly_meteo):
                output.insert(tk.END, f"\n⚠️ Unable to get weather details for {branch}. Skipping sales estimation.\n")
                continue

            # 🏖️ Holiday logic
            holiday_info = get_holiday_status(branch)

            output.insert(tk.END, f"📍 Branch: {branch}\n")

            # 🔁 Loop through both sources
            for source_name, raw_today, raw_tomorrow, today_type, tomorrow_type, hourly_report in [
                ("WeatherAPI", raw_today_wapi, raw_tomorrow_wapi, today_type_wapi, tomorrow_type_wapi, hourly_wapi),
                ("Open-Meteo", raw_today_meteo, raw_tomorrow_meteo, today_type_meteo, tomorrow_type_meteo, hourly_meteo)
            ]:
                if "unknown" in raw_today.lower() or not hourly_report:
                    output.insert(tk.END, f"\n⚠️ {source_name} data unavailable for {branch}. Skipping this source.\n")
                    continue

                # 🎯 Build tags
                today_tags = [today_type.lower(), today_name]
                tomorrow_tags = [tomorrow_type.lower(), tomorrow_name]
                if holiday_info["today_is_holiday"]:
                    today_tags.append("holiday")
                if holiday_info["tomorrow_is_holiday"]:
                    tomorrow_tags.append("holiday")
                if holiday_info["long_week_ahead"]:
                    today_tags.append("long weekend ahead")
                    tomorrow_tags.append("long weekend ahead")

                output.insert(tk.END, f"\n🌦️ Source: {source_name}\n")
                output.insert(tk.END, f"  Today: {raw_today} → {today_type}\n")
                output.insert(tk.END, f"  Tomorrow: {raw_tomorrow} → {tomorrow_type}\n")
                output.insert(tk.END, f"  Tags Today: {', '.join(today_tags)}\n")
                output.insert(tk.END, f"  Tags Tomorrow: {', '.join(tomorrow_tags)}\n")

                # 🔍 Flexible tag matching
                today_pattern = "|".join([re.escape(tag) for tag in today_tags])
                tomorrow_pattern = "|".join([re.escape(tag) for tag in tomorrow_tags])

                today_df = df[
                    (df["branch"] == branch) &
                    (df["day"] == today_name) &
                    (df["nature_of_the_day"].str.contains(today_pattern, na=False))
                ]
                tomorrow_df = df[
                    (df["branch"] == branch) &
                    (df["day"] == tomorrow_name) &
                    (df["nature_of_the_day"].str.contains(tomorrow_pattern, na=False))
                ]

                if today_df.empty:
                    today_df = df[(df["branch"] == branch) & (df["day"] == today_name)]
                if tomorrow_df.empty:
                    tomorrow_df = df[(df["branch"] == branch) & (df["day"] == tomorrow_name)]

                base_today = {col: int(today_df[col].mean()) if not today_df.empty else 0 for col in product_columns}
                base_tomorrow = {col: int(tomorrow_df[col].mean()) if not tomorrow_df.empty else 0 for col in product_columns}

                # 🕒 Hourly Weather Printout
                output.insert(tk.END, f"\n🕒 Hourly Weather ({source_name}):\n")
                seen_hours = set()
                for hour, temp, _, desc in hourly_report:
                    if hour not in seen_hours:
                        output.insert(tk.END, f"  {hour} → {desc}, {temp}°C\n")
                        seen_hours.add(hour)

                # 🔢 Scaling
                scaling_factor = get_weather_scaling_factor(hourly_report)
                output.insert(tk.END, f"\n📊 Scaling factor from {source_name}: {scaling_factor:.2f}\n")

                today_scaled = {item: int(value * scaling_factor) for item, value in base_today.items()}
                tomorrow_scaled = {item: int(value * scaling_factor) for item, value in base_tomorrow.items()}

                output.insert(tk.END, f"\n🤖 Production Suggestions ({source_name}):\n")
                output.insert(tk.END, f"  Today:\n")
                for item, value in today_scaled.items():
                    output.insert(tk.END, f"    {item}: {value}\n")
                output.insert(tk.END, f"  Tomorrow:\n")
                for item, value in tomorrow_scaled.items():
                    output.insert(tk.END, f"    {item}: {value}\n")

                output.insert(tk.END, "\n" + "-"*40 + "\n")

        output.insert(tk.END, "\n✅ Sales analysis complete.\n")

    except Exception as e:
        output.insert(tk.END, f"❌ Error: {e}\n")



def get_weather_report_for_all_branches():
    output.delete(1.0, tk.END)
    output.insert(tk.END, "📡 Fetching full-day weather report for all branches...\n\n")

    try:
        location_map = load_location_mapping()
        df = pd.read_excel(EXCEL_PATH)
        df.columns = [str(c).strip().lower().replace(" ", "_").replace(".", "_") for c in df.columns]

        if "branch" not in df.columns:
            raise ValueError("Missing 'Branch' column in Excel")

        branches = df["branch"].dropna().unique()

        for branch in branches:
            pincode = branch.split("-")[-1].strip()
            if pincode not in location_map:
                output.insert(tk.END, f"⚠️ Pincode {pincode} not found in mapping.\n\n")
                continue

            city, lat, lon = location_map[pincode]
            raw_today, _, today_type, _, today_temp, _ = get_weather_summary(lat, lon)

            output.insert(tk.END, f"📍 Branch: {branch}\n")
            output.insert(tk.END, f"🌦️ Today: {raw_today} → {today_type}\n")

            if "thunderstorm" in today_type.lower():
                output.insert(tk.END, f"⚠️ Thunderstorm expected → {today_type}\n", "storm")
                speak(f"Thunderstorm expected today in {branch}")
            elif "rain" in today_type.lower():
                output.insert(tk.END, f"🌧️ Rain expected → {today_type}\n", "rain")
                speak(f"Rain expected today in {branch}")

            output.insert(tk.END, "-" * 60 + "\n\n")

        output.insert(tk.END, "✅ Weather report complete.\n")

    except Exception as e:
        output.insert(tk.END, f"❌ Error: {e}\n")



# 🖥️ GUI setup
window = tk.Tk()
window.title("Sales Estimator Chatbot")
window.geometry("950x650")

btn1 = tk.Button(window, text="Analyse Sales Data and Generate Estimated Sales",
                 command=analyze_sales, bg="#007BFF", fg="white", font=("Segoe UI", 10, "bold"))
btn1.pack(pady=10)

btn2 = tk.Button(window, text="Get Weather Report for All Branches",
                 command=get_weather_report_for_all_branches, bg="#007BFF", fg="white", font=("Segoe UI", 10, "bold"))
btn2.pack(pady=10)

output = scrolledtext.ScrolledText(window, wrap=tk.WORD, width=110, height=30,
                                   bg="black", fg="#D3D3D3", font=("Consolas", 14))
output.tag_config("rain", foreground="orange", font=("Consolas", 14, "bold"))
output.tag_config("storm", foreground="red", font=("Consolas", 14, "bold"))
output.pack(padx=10, pady=10)

window.mainloop()