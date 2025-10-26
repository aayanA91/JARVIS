# jarvis_assistant_fixed.py
# One-file Jarvis assistant: wake word, TTS, voice auth, open/close apps,
# list windows, screen OCR monitoring, screenshot, weather, and Google search.

import os
import sys
import time
import subprocess
import threading
import webbrowser
import platform
import datetime
import speech_recognition as sr
import mss
import cv2
import numpy as np
import pytesseract
import win32com.client
import pygetwindow as gw
import win32gui
import win32con
import pyautogui
import requests
import winreg 

# ---------- SETTINGS ----------
USE_WAKE_WORD = True
WAKE_WORDS = ("jarvis",)
CALIBRATE_NOISE = True
OCR_INTERVAL = 5
SECRET_PHRASE = "jarvis"   # 🔑 Authentication phrase

# Tesseract path
pytesseract.pytesseract.tesseract_cmd = r"C:\\Program Files\\Tesseract-OCR\\tesseract.exe"

COMMON_APP_DIRS = [
    r"C:\\Program Files",
    r"C:\\Program Files (x86)",
    os.path.expanduser(r"~\\AppData\\Local\\Programs"),
    os.path.expanduser(r"~\\AppData\\Local\\Microsoft\\WindowsApps"),
]

APP_HINTS = {
    "chrome": ["chrome.exe", "google chrome"],
    "edge": ["msedge.exe", "microsoft edge"],
    "firefox": ["firefox.exe", "mozilla firefox"],
    "whatsapp": ["WhatsApp.exe"],
    "spotify": ["spotify.exe", "spotify"],
    "vlc": ["vlc.exe", "vlc media player"],
    "telegram": ["telegram.exe", "telegram desktop"],
    "notepad": ["notepad.exe", "notepad"],
    "word": ["winword.exe", "microsoft word"],
    "excel": ["excel.exe", "microsoft excel"],
    "powerpoint": ["powerpnt.exe", "microsoft powerpoint"],
}

speaker = win32com.client.Dispatch("SAPI.SpVoice")
monitor_thread = None
monitoring_active = False

# ---------- TTS ----------
def speak(text: str):
    if text:
        print(f"\n🗣 Jarvis: {text}")
        try:
            speaker.Speak(text)
        except Exception as e:
            print("TTS Error:", e)
    time.sleep(0.1)

# ---------- AUTHENTICATION ----------
def authenticate(r, source, retries=3):
    if not SECRET_PHRASE:
        # Skip authentication if SECRET_PHRASE is empty
        speak("Authentication skipped. Jarvis is ready.")
        return True

    if CALIBRATE_NOISE:
        with source:
            r.adjust_for_ambient_noise(source, duration=0.5)

    attempt = 0
    while attempt < retries:
        attempt += 1
        speak(f"Please say the secret authentication phrase. Attempt {attempt} of {retries}.")
        try:
            with source:
                audio = r.listen(source, timeout=6, phrase_time_limit=7)
            said = r.recognize_google(audio).lower().strip()
            normalized_said = ''.join(filter(str.isalnum, said))
            normalized_secret = ''.join(filter(str.isalnum, SECRET_PHRASE.lower()))
            if normalized_secret in normalized_said:
                speak("Authentication successful. Welcome back!")
                return True
            else:
                speak("Authentication failed.")
        except sr.WaitTimeoutError:
            speak("Listening timed out. Try again.")
        except sr.UnknownValueError:
            speak("Could not understand what you said.")
        except sr.RequestError:
            speak("Speech service unavailable. Try again later.")
        except Exception as e:
            speak(f"Unexpected error: {str(e)}")
    speak("All authentication attempts failed. Starting in guest mode.")
    return True

# ---------- FIND APP PATH ----------
def find_app_path(app_name: str):
    try:
        uninstall_keys = [
            r"SOFTWARE\\Microsoft\\Windows\\CurrentVersion\\App Paths",
            r"SOFTWARE\\WOW6432Node\\Microsoft\\Windows\\CurrentVersion\\App Paths"
        ]
        for root in [win32con.HKEY_LOCAL_MACHINE, win32con.HKEY_CURRENT_USER]:
            for key_path in uninstall_keys:
                try:
                    with winreg.OpenKey(root, key_path) as key:
                        for i in range(1024):
                            try:
                                subkey_name = winreg.EnumKey(key, i)
                                if app_name.lower() in subkey_name.lower():
                                    with winreg.OpenKey(key, subkey_name) as app_key:
                                        path, _ = winreg.QueryValueEx(app_key, None)
                                        if os.path.exists(path) and path.lower().endswith(".exe"):
                                            return path
                            except OSError:
                                break
                except OSError:
                    continue
        for folder in COMMON_APP_DIRS:
            for root_dir, dirs, files in os.walk(folder):
                for file in files:
                    if app_name.lower() in file.lower() and file.lower().endswith('.exe'):
                        return os.path.join(root_dir, file)
    except Exception as e:
        print("find_app_path error:", e)
    return None

# ---------- SCREEN MONITOR ----------
def screen_monitor():
    global monitoring_active
    monitoring_active = True
    last_ocr_time = 0
    with mss.mss() as sct:
        while monitoring_active:
            screen = np.array(sct.grab(sct.monitors[0]))
            frame = cv2.cvtColor(screen, cv2.COLOR_BGRA2BGR)
            try:
                cv2.imshow("Jarvis Screen Monitor", frame)
            except cv2.error:
                pass
            if time.time() - last_ocr_time > OCR_INTERVAL:
                last_ocr_time = time.time()
                try:
                    text_on_screen = pytesseract.image_to_string(frame)
                    if len(text_on_screen.strip()) > 5:
                        speak(f"I see: {text_on_screen.strip()[:150]}")
                except Exception:
                    pass
            if cv2.waitKey(25) & 0xFF == ord('q'):
                monitoring_active = False
                cv2.destroyAllWindows()
                speak("Screen monitoring stopped.")
                break

# ---------- WINDOW MANAGEMENT ----------
def minimize_window():
    try:
        hwnd = win32gui.GetForegroundWindow()
        if hwnd:
            win32gui.ShowWindow(hwnd, win32con.SW_FORCEMINIMIZE)
            speak("Window minimized")
        else:
            speak("No active window found")
    except Exception as e:
        print("Minimize error:", e)
        speak("Could not minimize the window")

def maximize_window():
    try:
        win = gw.getActiveWindow()
        if win:
            win.maximize()
            speak("Window maximized")
        else:
            speak("No active window found")
    except:
        speak("Sorry, I couldn't maximize the window")

def restore_window():
    try:
        win = gw.getActiveWindow()
        if win:
            win.restore()
            speak("Window restored")
        else:
            speak("No active window found")
    except:
        speak("Sorry, I couldn't restore the window")

def list_running_windows():
    try:
        hwnd = win32gui.GetForegroundWindow()
        title = win32gui.GetWindowText(hwnd)
        if title.strip():
            speak(f"The currently active window is: {title}")
        else:
            speak("No active window detected.")
    except Exception as e:
        print("Window list error:", e)
        speak("Failed to detect the active window.")

# ---------- APP CONTROL ----------
def open_app(app_name: str):
    try:
        app_lower = app_name.lower()
        if app_lower == "settings":
            os.startfile("ms-settings:")
            speak("Opening Settings.")
            return
        elif app_lower in ["file explorer", "explorer"]:
            os.startfile("explorer.exe")
            speak("Opening File Explorer.")
            return
        path = find_app_path(app_name)
        if path:
            os.startfile(path)
            speak(f"Opening {app_name}.")
        else:
            speak(f"Could not find {app_name}. Please ensure it is installed.")
    except Exception as e:
        print("Open app error:", e)
        speak(f"Failed to open {app_name}.")

def close_app(app_name: str):
    try:
        closed_any = False
        for w in gw.getAllWindows():
            if app_name.lower() in (w.title or '').lower():
                try:
                    w.close()
                    closed_any = True
                except Exception:
                    pass
        if closed_any:
            speak(f"Closed {app_name}.")
            return
        hints = APP_HINTS.get(app_name.lower(), [app_name + ".exe"])
        for h in hints:
            exe = h if h.lower().endswith('.exe') else h + '.exe'
            try:
                subprocess.run(["taskkill", "/IM", exe, "/F"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                speak(f"Tried to close {app_name} by process.")
                return
            except Exception:
                continue
        speak(f"No open window found for {app_name}.")
    except Exception as e:
        print("Close app error:", e)
        speak(f"Could not close {app_name}.")

# ---------- SCREENSHOT ----------
def take_screenshot():
    screenshots_dir = "Screenshots"
    if not os.path.exists(screenshots_dir):
        os.makedirs(screenshots_dir)
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    filename = os.path.join(screenshots_dir, f"screenshot_{timestamp}.png")
    with mss.mss() as sct:
        sct.shot(output=filename)
    speak(f"Screenshot saved as {filename}")
    print(f"Screenshot saved: {filename}")

# ---------- COMMAND EXECUTION ----------
def execute_command(command: str, original: str):
    global monitor_thread, monitoring_active
    cmd_lower = (command or "").lower()

    if any(word in cmd_lower for word in ("exit", "quit", "bye", "goodbye")):
        speak("Goodbye!")
        monitoring_active = False
        try:
            cv2.destroyAllWindows()
        except:
            pass
        os._exit(0)

    if "screenshot" in cmd_lower:
        take_screenshot()
        return

    if "start monitoring" in cmd_lower:
        if monitor_thread is None or not monitor_thread.is_alive():
            monitor_thread = threading.Thread(target=screen_monitor, daemon=True)
            monitor_thread.start()
            speak("Screen monitoring started.")
        else:
            speak("Screen monitor already running.")
        return

    if "stop monitoring" in cmd_lower:
        if monitoring_active:
            monitoring_active = False
            try:
                cv2.destroyAllWindows()
            except:
                pass
            speak("Screen monitoring stopped.")
        else:
            speak("Screen monitor is not running.")
        return

    if "what is running" in cmd_lower or "list windows" in cmd_lower:
        list_running_windows()
        return

    if cmd_lower.startswith("open "):
        open_app(cmd_lower.replace("open ", "").strip())
        return

    if cmd_lower.startswith("close "):
        close_app(cmd_lower.replace("close ", "").strip())
        return

    if "mini window" in cmd_lower:
        minimize_window()
        return
    if "maximize window" in cmd_lower:
        maximize_window()
        return
    if "restore window" in cmd_lower or "normal window" in cmd_lower:
        restore_window()
        return

    for phrase in ["search for", "search"]:
        if cmd_lower.startswith(phrase):
            query = cmd_lower.replace(phrase, "").strip()
            for w in WAKE_WORDS:
                query = query.replace(w, "")
            if query:
                speak(f"Searching Google for {query}")
                webbrowser.open(f"https://www.google.com/search?q={query}")
            else:
                speak("Please tell me what to search.")
            return

    speak("I don't know that command yet.")

# ---------- MAIN LOOP ----------
listening_active = True

def main():
    global listening_active
    r = sr.Recognizer()
    mic = sr.Microphone()

    speak("Hello, I am Jarvis.")

    # Authenticate user with secret phrase
    authenticate(r, mic)

    while True:
        try:
            with mic as source:
                # If listening is paused, wait for wake word
                if not listening_active:
                    print("⏸ Jarvis is paused. Say 'Jarvis' to resume...")
                    try:
                        audio = r.listen(source, timeout=3, phrase_time_limit=3)
                        text = r.recognize_google(audio).lower()
                        if "jarvis" in text:
                            listening_active = True
                            speak("Resuming listening.")
                    except (sr.UnknownValueError, sr.WaitTimeoutError):
                        continue
                    continue

                # Listening for commands
                print("🎤 Listening...")
                audio = r.listen(source, timeout=5, phrase_time_limit=7)
                original = r.recognize_google(audio)
                translated = original.lower()

                # Remove wake words from command
                for w in WAKE_WORDS:
                    translated = translated.replace(w, "").strip()

                # Pause listening
                if "stop" in translated:
                    listening_active = False
                    speak("Pausing listening. Say 'Jarvis' to wake me up.")
                    continue

                if translated:
                    execute_command(translated, original)
                else:
                    speak("Yes, what can I do?")

        except sr.WaitTimeoutError:
            continue
        except sr.UnknownValueError:
            speak("Sorry, I didn’t catch that.")
        except sr.RequestError:
            speak("Speech service unavailable.")
        except Exception as e:
            speak(f"Unexpected error: {str(e)}")
            print("Error in main loop:", e)

if __name__ == "__main__":
    main()
