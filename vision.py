import os
import sys
import time
import socket
import datetime
import webbrowser
import winsound

BASE = os.path.dirname(os.path.abspath(__file__))
os.chdir(BASE)

# When Vision runs with no window, write messages to a log file
if sys.stdout is None or sys.executable.lower().endswith("pythonw.exe"):
    _log = open(os.path.join(BASE, "vision.log"), "a", buffering=1, encoding="utf-8")
    sys.stdout = _log
    sys.stderr = _log

from dotenv import load_dotenv
load_dotenv(os.path.join(BASE, ".env"))

import speech_recognition as sr
import win32com.client
from groq import Groq
from ddgs import DDGS

# If you get a "model not found" error, pick a current model on console.groq.com
MODEL = "openai/gpt-oss-120b"

client = Groq()  # reads GROQ_API_KEY from the .env file

SESSION_SECONDS = 15   # how long Vision waits for you after the wake word

WAKE_WORDS = ["vision"]
SLEEP_WORDS = ["goodbye", "good bye", "bye", "sleep", "that's all", "thats all"]
QUIT_WORDS = ["quit", "exit"]

# Questions with these words or phrases are answered with a web search
SEARCH_TRIGGERS = [
    "who won", "winner", "latest", "recent", "recently", "current", "currently",
    "today", "tonight", "yesterday", "tomorrow", "this week", "this month",
    "this year", "this season", "right now", "news", "score", "price",
    "weather", "released", "release date", "prime minister", "president",
    "ceo", "search", "search for", "look up", "last season", "last year",
    "last month", "last week", "most recent", "won", "winners", "who is the",
]

SYSTEM_PROMPT = (
    "You are Vision, a friendly voice assistant. Your answers are spoken aloud, "
    "so reply in plain simple words, in 1 to 3 short sentences. "
    "Never use lists, bullet points, markdown or emojis. "
    "If you are not sure about a fact, say you are not sure. "
    "Never guess names, winners, dates or numbers."
)

history = []  # remembers the recent chat

# ---------- VOICE OUT ----------

voice = win32com.client.Dispatch("SAPI.SpVoice")
voice.Rate = 1  # a little faster than normal

def speak(text):
    print("Vision:", text, flush=True)
    try:
        voice.Speak(text, 16)  # 16 = read as plain text
    except Exception as e:
        print("Voice error:", e, flush=True)

def beep_wake():
    winsound.Beep(1000, 90)

def beep_sleep():
    winsound.Beep(600, 90)

# ---------- VOICE IN ----------

r = sr.Recognizer()
r.energy_threshold = 120          # lower number = more sensitive microphone
r.dynamic_energy_threshold = False
r.pause_threshold = 0.6           # how long a pause ends your sentence
r.non_speaking_duration = 0.4

def flush(source):
    """Throw away old sound (for example Vision's own voice)."""
    try:
        stream = source.stream.pyaudio_stream
        waiting = stream.get_read_available()
        if waiting:
            stream.read(waiting, exception_on_overflow=False)
    except Exception:
        pass

def hear(source, timeout=5, limit=8):
    try:
        audio = r.listen(source, timeout=timeout, phrase_time_limit=limit)
    except sr.WaitTimeoutError:
        return ""
    try:
        return r.recognize_google(audio).lower()
    except sr.UnknownValueError:
        return ""
    except sr.RequestError as e:
        print("Internet problem:", e, flush=True)
        return ""

def remove_wake_word(text):
    for w in WAKE_WORDS:
        text = text.replace(w, "")
    return text.strip()

def has_word(command, options):
    """True only for whole words or phrases (so 'quite' does not match 'quit')."""
    padded = " " + command + " "
    return any(" " + o + " " in padded for o in options)

def wait_for_internet(max_seconds=90):
    start = time.time()
    while time.time() - start < max_seconds:
        try:
            socket.create_connection(("8.8.8.8", 53), timeout=2).close()
            return True
        except OSError:
            time.sleep(1)
    return False

# ---------- AI BRAIN ----------

def now_text():
    return datetime.datetime.now().strftime("%A, %d %B %Y, %I:%M %p")

def ask_ai(question):
    history.append({"role": "user", "content": question})
    system = SYSTEM_PROMPT + " The current date and time is " + now_text() + "."
    try:
        reply = client.chat.completions.create(
            model=MODEL,
            messages=[{"role": "system", "content": system}] + history[-10:],
            max_completion_tokens=500,
        )
        answer = (reply.choices[0].message.content or "").strip()
        history.append({"role": "assistant", "content": answer})
        return answer
    except Exception as e:
        print("AI error:", e, flush=True)
        history.pop()
        return "Sorry, I could not reach my brain. Please check the internet or the key."

# ---------- WEB SEARCH SKILL ----------

def web_search(query, count=5):
    try:
        results = DDGS().text(query, max_results=count)
        lines = []
        for item in results:
            lines.append(item.get("title", "") + ": " + item.get("body", ""))
        return "\n".join(lines)
    except Exception as e:
        print("Search error:", e, flush=True)
        return ""

def ask_with_search(question):
    speak("Let me check.")
    query = question
    for w in ["search for", "look up", "search"]:
        query = query.replace(w, "")
    query = query.strip() or question

    found = web_search(query)
    print("Search results:\n" + found, flush=True)
    if not found:
        return "Sorry, I could not search the web right now."

    prompt = (
        "Answer the question using ONLY the search results below. "
        "Reply in at most 2 short spoken sentences. For news, mention only the top 2 or 3 stories. "
        "Question: " + question + "\n\nSearch results:\n" + found
    )
    system = SYSTEM_PROMPT + " The current date and time is " + now_text() + "."
    try:
        reply = client.chat.completions.create(
            model=MODEL,
            messages=[{"role": "system", "content": system}]
                     + history[-6:] + [{"role": "user", "content": prompt}],
            max_completion_tokens=500,
        )
        answer = (reply.choices[0].message.content or "").strip()
        history.append({"role": "user", "content": question})
        history.append({"role": "assistant", "content": answer})
        return answer
    except Exception as e:
        print("AI error:", e, flush=True)
        return "Sorry, I could not reach my brain. Please check the internet or the key."

# ---------- COMMANDS ----------

def handle(command):
    """Returns 'ok', 'sleep' or 'quit'."""
    words = command.split()
    short = len(words) <= 4

    if short and has_word(command, QUIT_WORDS):
        speak("Okay, shutting down Vision.")
        return "quit"
    if short and has_word(command, SLEEP_WORDS):
        speak("Okay, call me when you need me.")
        return "sleep"

    # Short questions about time and date (can ask for both together)
    is_short = len(words) <= 7
    wants_time = is_short and "time" in words
    wants_date = is_short and ("date" in words or "day" in words)

    if wants_time or wants_date:
        now = datetime.datetime.now()
        parts = []
        if wants_date:
            parts.append("Today is " + now.strftime("%A, %d %B %Y") + ".")
        if wants_time:
            parts.append("The time is " + now.strftime("%I:%M %p") + ".")
        speak(" ".join(parts))
    elif "open youtube" in command:
        speak("Opening YouTube")
        webbrowser.open("https://www.youtube.com")
    elif has_word(command, SEARCH_TRIGGERS):
        speak(ask_with_search(command))
    else:
        speak(ask_ai(command))
    return "ok"

# ---------- SESSION: talk without the wake word ----------

def session(source, command):
    """After the wake word. Returns False if Vision should quit."""
    last_activity = time.time()
    while True:
        if command:
            result = handle(command)
            flush(source)
            if result == "quit":
                return False
            if result == "sleep":
                beep_sleep()
                return True
            last_activity = time.time()

        print("Listening (session)...", flush=True)
        heard = hear(source, timeout=SESSION_SECONDS, limit=12)

        if not heard:
            # Nothing understood. End only after real silence.
            if time.time() - last_activity >= SESSION_SECONDS:
                print("Session ended: silence", flush=True)
                beep_sleep()
                return True
            command = ""
            continue

        last_activity = time.time()
        command = remove_wake_word(heard)

        if not command:
            # You only said "Vision" again: stay awake and keep listening
            print("Wake word again: still listening", flush=True)
            beep_wake()
            flush(source)
            continue

        print("You:", command, flush=True)

# ---------- MAIN ----------

def main():
    wait_for_internet()
    with sr.Microphone() as source:   # the microphone stays open all the time
        speak("Vision is ready")
        flush(source)
        running = True
        while running:
            heard = hear(source, timeout=5, limit=6)
            if not heard:
                continue
            print("Heard:", heard, flush=True)
            if not any(w in heard for w in WAKE_WORDS):
                continue

            command = remove_wake_word(heard)
            if not command:
                beep_wake()      # instant signal: I am listening
                flush(source)
            running = session(source, command)

try:
    main()
except KeyboardInterrupt:
    print("\nVision stopped.", flush=True)