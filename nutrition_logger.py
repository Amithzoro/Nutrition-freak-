#!/usr/bin/env python3
"""
nutrition_logger.py
Cleaned and runnable (as a starting point) version of the code you uploaded.
Features:
- Loads recipes.json (expected in same folder)
- Voice feedback (pyttsx3)
- Voice input (SpeechRecognition + PyAudio)
- Image preview (Pillow)
- Fuzzy match recipes (rapidfuzz)
- Saves food log to an Excel file (pandas + openpyxl)
This script focuses on clarity and correct function names; it is a starting point -- test and adapt on your system.
"""

import json
import os
import sys
from datetime import datetime

# Optional, external libraries (import errors will be handled later)
try:
    import pandas as pd
except Exception:
    pd = None

try:
    import pyttsx3
except Exception:
    pyttsx3 = None

try:
    import speech_recognition as sr
except Exception:
    sr = None

try:
    from PIL import Image
except Exception:
    Image = None

try:
    from rapidfuzz import process, fuzz
except Exception:
    process = None
    fuzz = None

try:
    import tkinter as tk
    from tkinter import filedialog
except Exception:
    tk = None
    filedialog = None


# Configuration
RECIPES_FILE = "recipes.json"
LOG_FILENAME = "food_log.xlsx"


def speak_engine():
    """Return initialized pyttsx3 engine or a dummy function when unavailable."""
    if pyttsx3 is None:
        def _noop(msg):
            print("[TTS unavailable] " + msg)
        return type("Engine", (), {"say": lambda self, t: _noop(t),
                                   "runAndWait": lambda self: None})()
    engine = pyttsx3.init()
    engine.setProperty("rate", 150)
    return engine


def speak(engine, text):
    try:
        engine.say(text)
        engine.runAndWait()
    except Exception:
        print("TTS error:", text)


def load_recipes():
    if not os.path.exists(RECIPES_FILE):
        print(f"{RECIPES_FILE} not found. Create a JSON file with recipe entries.")
        return []
    try:
        with open(RECIPES_FILE, "r", encoding="utf-8") as f:
            data = json.load(f)
            # Expecting list of dicts with at least "title"
            return data if isinstance(data, list) else []
    except json.JSONDecodeError:
        print("recipes.json invalid JSON.")
        return []


def load_log():
    if pd is None:
        print("pandas not installed — cannot load or save Excel logs.")
        return []
    if os.path.exists(LOG_FILENAME):
        try:
            df = pd.read_excel(LOG_FILENAME)
            return df.to_dict(orient="records")
        except Exception as e:
            print("Could not read log file:", e)
            return []
    return []


def save_log(records):
    if pd is None:
        print("pandas not installed — cannot save log.")
        return
    try:
        df = pd.DataFrame(records)
        df.to_excel(LOG_FILENAME, index=False)
        print(f"Saved log to {LOG_FILENAME}")
    except Exception as e:
        print("Error saving log:", e)


def upload_image():
    """Open a file dialog to choose an image and show it. Returns path or None."""
    if filedialog is None:
        print("tkinter not available — image upload disabled.")
        return None
    root = tk.Tk()
    root.withdraw()
    path = filedialog.askopenfilename(title="Select Meal Image",
                                      filetypes=[("Image files", "*.jpg *.jpeg *.png *.bmp *.gif")])
    root.destroy()
    if not path:
        print("No image selected.")
        return None
    if Image:
        try:
            img = Image.open(path)
            img.show()
        except Exception as e:
            print("Could not open image:", e)
    print("Image loaded:", path)
    return path


def listen_food(timeout=5):
    """Listen for a short voice input and return recognized text (lowercased title)"""
    if sr is None:
        print("SpeechRecognition not installed — text input fallback.")
        return input("Type food name: ").strip().title()
    recognizer = sr.Recognizer()
    with sr.Microphone() as source:
        print("Speak the food name...")
        recognizer.adjust_for_ambient_noise(source, duration=0.5)
        try:
            audio = recognizer.listen(source, timeout=timeout)
        except sr.WaitTimeoutError:
            print("Listening timed out.")
            return None
    try:
        text = recognizer.recognize_google(audio)
        print("You said:", text)
        return text.title()
    except sr.UnknownValueError:
        print("Could not understand audio.")
        return None
    except sr.RequestError as e:
        print("Speech service error:", e)
        return None


def detect_food(food_name, recipes):
    """Use rapidfuzz to find the best matches from recipe titles."""
    if not recipes:
        print("No recipes loaded.")
        return None
    titles = [r.get("title", "") for r in recipes]
    if process is None:
        # Fallback: simple substring match
        for r in recipes:
            if food_name.lower() in r.get("title", "").lower():
                return r
        return None
    matches = process.extract(food_name, titles, scorer=fuzz.WRatio, limit=5)
    filtered = [m for m in matches if m[1] > 60]
    if not filtered:
        return None
    if len(filtered) == 1:
        sel_title = filtered[0][0]
    else:
        print("Multiple matches:")
        for i, m in enumerate(filtered, 1):
            print(f"{i}. {m[0]} (score {m[1]})")
        try:
            choice = int(input(f"Enter number (1-{len(filtered)}): ")) - 1
            sel_title = filtered[choice][0]
        except Exception:
            sel_title = filtered[0][0]
    # find recipe dict
    for r in recipes:
        if r.get("title") == sel_title:
            return r
    return None


def add_meal(records, recipes, engine):
    image_path = upload_image()
    # allow user to type or speak
    food_name = listen_food()
    if not food_name:
        return
    recipe = detect_food(food_name, recipes)
    if not recipe:
        print("Recipe not found.")
        speak(engine, "Food not found. Please try again.")
        return
    record = {
        "Datetime": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        "Meal": recipe.get("title"),
        "Country": recipe.get("country", "Unknown"),
        "Calories": recipe.get("calories", 0),
        "Protein": recipe.get("protein", 0),
        "Carbs": recipe.get("carbs", 0),
        "Fat": recipe.get("fat", 0),
        "Fiber": recipe.get("fiber", 0),
        "ImagePath": image_path or ""
    }
    records.append(record)
    print(f"Meal '{record['Meal']}' logged.")
    speak(engine, f"Meal {record['Meal']} added successfully.")
    # simple health tips
    try:
        protein = float(record.get("Protein") or 0)
        carbs = float(record.get("Carbs") or 0)
        fiber = float(record.get("Fiber") or 0)
        if protein < 15:
            print("Tip: Add more protein for muscle recovery.")
        if carbs > 70:
            print("Tip: High carbs — balance with exercise.")
        if fiber < 5:
            print("Tip: Include vegetables/fruits for better gut health.")
    except Exception:
        pass
    save_log(records)


def main():
    engine = speak_engine()
    recipes = load_recipes()
    records = load_log()
    speak(engine, "Welcome to Global Nutrition Logger")
    while True:
        print("\n" + "=" * 40)
        print("Global Nutrition Logger with Voice Assistant")
        print("=" * 40)
        print("1. Add a meal")
        print("2. Exit")
        choice = input("Choose 1 or 2: ").strip()
        if choice == "1":
            add_meal(records, recipes, engine)
        elif choice == "2":
            speak(engine, "Goodbye!")
            break
        else:
            print("Invalid choice.")


if __name__ == "__main__":
    main()
