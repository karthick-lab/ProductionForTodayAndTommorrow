import tkinter as tk
from tkinter import scrolledtext
import pandas as pd
import requests
from datetime import datetime

EXCEL_PATH = "C:/Users/admin/Desktop/tracker/Business Sales Tracker.xlsx"

def load_pincode_mapping():
    df_map = pd.read_excel(EXCEL_PATH, sheet_name="Pincode")
    df_map.columns = [str(c).strip().lower().replace(" ", "_") for c in df_map.columns]
    return dict(zip(df_map["pincode"].astype(str), df_map["city"].astype(str)))


from datetime import datetime


def get_full_day_weather(city_name):
    try:
        # Geocode city name to lat/lon
        geo_url = f"https://geocoding-api.open-meteo.com/v1/search?name={city_name}&count=1"
        geo_res = requests.get(geo_url, timeout=5).json()
        if "results" not in geo_res or not geo_res["results"]:
            raise Exception("Location not found")

        lat = geo_res["results"][0]["latitude"]
        lon = geo_res["results"][0]["longitude"]
        location_name = geo_res["results"][0]["name"]

        # Fetch hourly forecast
        weather_url = (
            f"https://api.open-meteo.com/v1/forecast?"
            f"latitude={lat}&longitude={lon}&hourly=temperature_2m,weathercode&timezone=auto"
        )
        weather_res = requests.get(weather_url, timeout=5).json()
        times = weather_res["hourly"]["time"]
        temps = weather_res["hourly"]["temperature_2m"]
        codes = weather_res["hourly"]["weathercode"]

        # Weather code mapping
        times = weather_res["hourly"]["time"]
        temps = weather_res["hourly"]["temperature_2m"]
        codes = weather_res["hourly"]["weathercode"]

        code_map = {
            0: "Clear sky", 1: "Mainly clear", 2: "Partly cloudy", 3: "Overcast",
            45: "Fog", 48: "Depositing rime fog",
            51: "Light drizzle", 53: "Moderate drizzle", 55: "Dense drizzle",
            56: "Light freezing drizzle", 57: "Dense freezing drizzle",
            61: "Slight rain", 63: "Moderate rain", 65: "Heavy rain",
            66: "Light freezing rain", 67: "Heavy freezing rain",
            71: "Slight snow fall", 73: "Moderate snow fall", 75: "Heavy snow fall",
            77: "Snow grains", 80: "Slight rain showers", 81: "Moderate rain showers", 82: "Violent rain showers",
            85: "Slight snow showers", 86: "Heavy snow showers",
            95: "Thunderstorm", 96: "Thunderstorm with slight hail", 99: "Thunderstorm with heavy hail"
        }

        today = datetime.now().date()
        report = []

        for t, temp, code in zip(times, temps, codes):
            dt = datetime.fromisoformat(t)
            if dt.date() == today:
                hour = dt.strftime("%H:%M")
                description = code_map.get(code, "Unknown")
                report.append((hour, temp, code, description))
                if len(report) == 24:
                    break

        return location_name, report



    except Exception as e:
        print(f"Hourly weather fetch failed for {city_name}: {e}")
        return "Unknown", []


def get_weather_summary(pincode, pincode_to_city):
    try:
        city_name = pincode_to_city.get(pincode)
        if not city_name:
            raise Exception("Pincode not mapped")

        # Step 1: Geocode city name to lat/lon
        geo_url = f"https://geocoding-api.open-meteo.com/v1/search?name={city_name}&count=1"
        geo_res = requests.get(geo_url, timeout=5).json()
        if "results" not in geo_res or not geo_res["results"]:
            raise Exception("Location not found")

        lat = geo_res["results"][0]["latitude"]
        lon = geo_res["results"][0]["longitude"]
        location_name = geo_res["results"][0]["name"]

        # Step 2: Fetch weather forecast
        weather_url = (
            f"https://api.open-meteo.com/v1/forecast?"
            f"latitude={lat}&longitude={lon}&hourly=temperature_2m,weathercode&timezone=auto"
        )
        weather_res = requests.get(weather_url, timeout=5).json()
        codes = weather_res["hourly"]["weathercode"]
        temps = weather_res["hourly"]["temperature_2m"]

        # Use midday forecast (hour 12 and 36)
        today_code = codes[12]
        tomorrow_code = codes[36]
        today_temp = temps[12]
        tomorrow_temp = temps[36]

        def classify(code):
            if code in [61, 63, 65, 80, 81, 82]:
                return "Rainy Day"
            elif code in [0, 1]:
                return "Normal Day"
            elif code in [2, 3]:
                return "Cloudy Day"
            else:
                return "Normal Day"

        return (
            f"{location_name} → code {today_code}, {today_temp}°C",
            f"{location_name} → code {tomorrow_code}, {tomorrow_temp}°C",
            classify(today_code),
            classify(tomorrow_code)
        )

    except Exception as e:
        print(f"Weather fetch failed for {pincode}: {e}")
        return "no data", "no data", "Normal Day", "Normal Day"

def analyze_sales():
    output.delete(1.0, tk.END)
    output.insert(tk.END, "🔍 Starting sales analysis...\n\n")

    try:
        pincode_to_city = load_pincode_mapping()
        df = pd.read_excel(EXCEL_PATH)
        df.columns = [str(c).strip().lower().replace(" ", "_").replace(".", "_") for c in df.columns]

        df = df.loc[:, df.columns.notna()]
        df = df[[col for col in df.columns if not col.startswith("unnamed")]]

        required = ["branch", "nature_of_the_day", "date_1"]
        for col in required:
            if col not in df.columns:
                raise ValueError(f"Missing required column: '{col}'")

        df["date"] = pd.to_datetime(df["date_1"], errors="coerce")
        df = df[df["date"].notna()]
        df["day_type"] = df["date"].apply(lambda d: "Weekend" if d.weekday() >= 5 else "Normal Day")

        branches = df["branch"].dropna().unique()
        output.insert(tk.END, f"✅ Loaded Excel file with {len(df)} rows.\n")
        output.insert(tk.END, f"📦 Branches found: {list(branches)}\n\n")

        product_columns = [col for col in df.columns[5:] if col not in ["nature_of_the_day", "branch", "date_1", "date", "day_type"]]
        if not product_columns:
            output.insert(tk.END, "⚠️ No valid product columns found. Skipping analysis.\n")
            return

        for branch in branches:
            branch_df = df[df["branch"] == branch]
            pincode = branch.split("-")[-1].strip()

            raw_today, raw_tomorrow, today_type, tomorrow_type = get_weather_summary(pincode, pincode_to_city)

            output.insert(tk.END, f"📍 Branch: {branch}\n")
            output.insert(tk.END, f"🌦️ Weather Report:\n")
            output.insert(tk.END, f"  Today: {raw_today} → {today_type}\n")
            output.insert(tk.END, f"  Tomorrow: {raw_tomorrow} → {tomorrow_type}\n")

            today_df = branch_df[branch_df["nature_of_the_day"].str.strip().str.lower() == today_type.lower()]
            tomorrow_df = branch_df[branch_df["nature_of_the_day"].str.strip().str.lower() == tomorrow_type.lower()]

            if today_df.empty:
                today_df = branch_df[branch_df["nature_of_the_day"].notna()]
            if tomorrow_df.empty:
                tomorrow_df = branch_df[branch_df["nature_of_the_day"].notna()]

            today_estimates = {col: int(today_df[col].mean()) if not today_df.empty else 0 for col in product_columns}
            tomorrow_estimates = {col: int(tomorrow_df[col].mean()) if not tomorrow_df.empty else 0 for col in product_columns}

            output.insert(tk.END, f"\n🤖 Production Suggestions:\n")
            output.insert(tk.END, f"  Today:\n")
            for item, value in today_estimates.items():
                output.insert(tk.END, f"    {item}: {value}\n")
            output.insert(tk.END, f"  Tomorrow:\n")
            for item, value in tomorrow_estimates.items():
                output.insert(tk.END, f"    {item}: {value}\n")
            output.insert(tk.END, "\n" + "-"*60 + "\n\n")

        output.insert(tk.END, "✅ Sales analysis complete.\n")

    except Exception as e:
        output.insert(tk.END, f"❌ Error: {e}\n")


import pyttsx3
engine = pyttsx3.init()

def speak(text):
    engine.setProperty('rate', 140)
    engine.say(text)
    engine.runAndWait()


def get_weather_report_for_all_branches():
    output.delete(1.0, tk.END)
    output.insert(tk.END, "📡 Fetching full-day weather report for all branches...\n\n")

    try:
        pincode_to_city = load_pincode_mapping()
        df = pd.read_excel(EXCEL_PATH)
        df.columns = [str(c).strip().lower().replace(" ", "_").replace(".", "_") for c in df.columns]

        if "branch" not in df.columns:
            raise ValueError("Missing 'Branch' column in Excel")

        branches = df["branch"].dropna().unique()

        for branch in branches:
            pincode = branch.split("-")[-1].strip()
            city = pincode_to_city.get(pincode)
            if not city:
                output.insert(tk.END, f"❌ Pincode {pincode} not mapped for branch {branch}\n\n")
                continue

            location_name, hourly_report = get_full_day_weather(city)
            output.insert(tk.END, f"📍 Branch: {branch} ({location_name})\n")
            output.insert(tk.END, f"🕒 24-Hour Forecast for Today:\n")
            for hour, temp, code, description in hourly_report:
                desc_lower = description.lower()

                if "thunderstorm" in desc_lower:
                    output.insert(tk.END, f"  {hour} → {temp}°C, code {code} → {description}\n", "storm")
                    speak(f"⚠️ Thunderstorm expected at {hour} in {branch}")
                elif "rain" in desc_lower:
                    output.insert(tk.END, f"  {hour} → {temp}°C, code {code} → {description}\n", "rain")
                    speak(f"Rain expected at {hour} in {branch}")
                else:
                    output.insert(tk.END, f"  {hour} → {temp}°C, code {code} → {description}\n")

            output.insert(tk.END, "\n" + "-"*60 + "\n\n")

        output.insert(tk.END, "✅ Weather report complete.\n")

    except Exception as e:
        output.insert(tk.END, f"❌ Error: {e}\n")



# GUI setup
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

# Keep your existing analyze_sales() and get_weather_summary() functions here
# (unchanged from previous version)

window.mainloop()