import os
import sys
import time
import json
import math
import random
import socket
import ctypes
import signal
import datetime
import threading
import traceback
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

import numpy as np
import pythoncom
import speech_recognition as sr
import win32com.client
from groq import Groq
from ddgs import DDGS
from PyQt6.QtCore import Qt, QTimer, QPointF, QRect
from PyQt6.QtGui import (QPainter, QColor, QPen, QPolygonF,
                         QRadialGradient, QBrush, QGuiApplication)
from PyQt6.QtWidgets import QApplication, QWidget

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
    "Never guess names, winners, dates or numbers. Never read out web links or URLs."
)

history = []  # remembers the recent chat


# ---------- SHARED STATE (the voice side tells the screen side what is happening) ----------

class UIState:
    state = "sleep"    # "sleep", "listening" or "speaking"
    quit = False

ui = UIState()


# ---------- VOICE OUT ----------

voice = None  # created inside the voice thread

def speak(text, show=True):
    print("Vision:", text, flush=True)
    prev = ui.state
    if show and prev != "sleep":
        ui.state = "speaking"
    try:
        voice.Speak(text, 16)  # 16 = read as plain text
    except Exception as e:
        print("Voice error:", e, flush=True)
    finally:
        if ui.state == "speaking":
            ui.state = prev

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

import urllib.parse

NEWS_REGION = "in-en"      # news from India. Use "wt-wt" for news from the whole world
NEWS_WORDS = ["news", "headline", "headlines"]
FILLER = {
    "so", "what", "whats", "is", "are", "the", "of", "me", "tell", "give", "read",
    "show", "can", "you", "please", "today", "todays", "latest", "top", "a", "to",
    "about", "on", "for", "in", "search", "look", "up", "any", "some",
}
NUMBER_WORDS = {"one": 1, "two": 2, "three": 3, "four": 4, "five": 5,
                "to": 2, "too": 2, "for": 4,
                "1": 1, "2": 2, "3": 3, "4": 4, "5": 5}
ORDINALS = {"first": 1, "second": 2, "third": 3, "fourth": 4, "fifth": 5,
            "1": 1, "2": 2, "3": 3, "4": 4, "5": 5}

news_items = []       # the last headlines, so you can say "open number 2"
last_news = 0         # the news number we talked about last
last_youtube = ""     # the last YouTube topic, so you can say "play it"


def simplify_query(q):
    words = [w for w in q.replace("'", "").split() if w not in FILLER]
    return " ".join(words)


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
    if not found:
        simple = simplify_query(query)
        if simple and simple != query:
            found = web_search(simple)
    print("Search results:\n" + found, flush=True)
    if not found:
        return "Sorry, I could not find anything about that."

    prompt = (
        "Answer the question using ONLY the search results below. "
        "If the results do not clearly contain the answer, say you could not find it. "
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


# ---------- NEWS SKILL ----------

def news_search(query, count=8):
    for limit in ("d", "w", None):      # today, this week, any time
        try:
            results = DDGS().news(query, region=NEWS_REGION, timelimit=limit, max_results=count)
            if results:
                return results
        except Exception as e:
            print("News search error:", e, flush=True)
    return []


def news_topic(command):
    skip = FILLER | set(NEWS_WORDS)
    words = [w for w in command.replace("'", "").split() if w not in skip]
    return " ".join(words)


def read_headlines(command):
    global news_items, last_news
    topic = news_topic(command)
    query = (topic + " news") if topic else "top news headlines"
    speak("Let me check the news.")
    items = news_search(query)
    news_items = [i for i in items if i.get("title")][:5]
    last_news = 0
    if not news_items:
        return "Sorry, I could not find the news right now."
    speak("Here are the top headlines.")
    for n, item in enumerate(news_items, start=1):
        speak("Number " + str(n) + ". " + item["title"])
    return "Say tell me more about a number, or open a number."


def find_number(words):
    for i, w in enumerate(words):
        if w == "number" and i + 1 < len(words) and words[i + 1] in NUMBER_WORDS:
            return NUMBER_WORDS[words[i + 1]]
    for w in words:
        if w in ORDINALS:
            return ORDINALS[w]
    return None


def news_follow_up(words):
    """Returns ('open' or 'details', number) when you talk about a headline."""
    if not news_items or "youtube" in words:
        return None
    action = None
    if "open" in words:
        action = "open"
    elif any(w in words for w in ("more", "details", "explain", "read")):
        action = "details"
    if action is None:
        return None
    number = find_number(words)
    if number is None and last_news and any(w in words for w in ("it", "that", "this")):
        number = last_news
    if number is None or not (1 <= number <= len(news_items)):
        return None
    return action, number


def news_details(number):
    global last_news
    item = news_items[number - 1]
    last_news = number
    question = ("Explain this news in simple words. Headline: " + item["title"]
                + ". Details: " + (item.get("body") or ""))
    return ask_ai(question)


def open_news(number):
    global last_news
    item = news_items[number - 1]
    last_news = number
    webbrowser.open(item.get("url") or "https://news.google.com")
    return "Opening number " + str(number)


# ---------- YOUTUBE SKILL ----------

def youtube_topic(command):
    t = " " + command + " "
    for w in ["can you", "could you", "please", "in youtube", "on youtube", "youtube",
              "search for", "search", "play", "watch", "find", "open", "the video",
              "a video", "video", "for me"]:
        t = t.replace(" " + w + " ", " ")
    return " ".join(t.split())


def youtube_results(topic):
    webbrowser.open("https://www.youtube.com/results?search_query="
                    + urllib.parse.quote_plus(topic))


def youtube_play(topic):
    try:
        results = DDGS().videos(topic + " youtube", max_results=8)
        for v in results:
            link = v.get("content") or ""
            if "youtube.com/watch" in link or "youtu.be/" in link:
                title = (v.get("title") or topic)[:80]
                webbrowser.open(link)
                return "Playing " + title
    except Exception as e:
        print("Video search error:", e, flush=True)
    youtube_results(topic)
    return "I could not pick a video, so I opened the search results."


def youtube_command(command):
    global last_youtube
    words = command.split()
    topic = youtube_topic(command)
    if topic in ("it", "that", "this", "the trailer", "the one", "the video") and last_youtube:
        topic = last_youtube
    if not topic:
        webbrowser.open("https://www.youtube.com")
        return "Opening YouTube"
    last_youtube = topic
    if "play" in words or "watch" in words:
        return youtube_play(topic)
    youtube_results(topic)
    return "Searching YouTube for " + topic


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

    is_short = len(words) <= 7
    wants_time = is_short and "time" in words
    wants_date = is_short and ("date" in words or has_word(
        command, ["what day", "which day", "day is it", "day today"]))
    follow = news_follow_up(words)

    if wants_time or wants_date:
        now = datetime.datetime.now()
        parts = []
        if wants_date:
            parts.append("Today is " + now.strftime("%A, %d %B %Y") + ".")
        if wants_time:
            parts.append("The time is " + now.strftime("%I:%M %p") + ".")
        speak(" ".join(parts))
    elif follow:
        action, number = follow
        if action == "open":
            speak(open_news(number))
        else:
            speak(news_details(number))
    elif "youtube" in words or command.startswith("play "):
        speak(youtube_command(command))
    elif has_word(command, NEWS_WORDS) and len(words) <= 10:
        speak(read_headlines(command))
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


# ---------- VOICE THREAD ----------

def engine_main():
    global voice
    try:
        pythoncom.CoInitialize()
        voice = win32com.client.Dispatch("SAPI.SpVoice")
        voice.Rate = 1  # a little faster than normal

        wait_for_internet()
        with sr.Microphone() as source:   # the microphone stays open all the time
            speak("Vision is ready", show=False)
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
                ui.state = "listening"      # the sphere pops up
                if not command:
                    beep_wake()             # instant signal: I am listening
                    flush(source)
                running = session(source, command)
                ui.state = "sleep"          # the sphere fades away
    except Exception:
        traceback.print_exc()
    finally:
        ui.state = "sleep"
        ui.quit = True


# ---------- THE SPHERE (screen side) ----------

R_SMALL = 58          # sphere size in the corner
HALF = 120            # half the size of the small window
GRACE = 1.0           # seconds to ignore keys right after the sphere pops up
N_POINTS = 2200       # number of dots (lower it if your laptop is slow)
POS_FILE = os.path.join(BASE, "vision_pos.json")

class LASTINPUTINFO(ctypes.Structure):
    _fields_ = [("cbSize", ctypes.c_uint), ("dwTime", ctypes.c_uint)]

def last_input_tick():
    """Windows tells us WHEN the last keyboard or mouse input happened (never what)."""
    info = LASTINPUTINFO()
    info.cbSize = ctypes.sizeof(LASTINPUTINFO)
    ctypes.windll.user32.GetLastInputInfo(ctypes.byref(info))
    return info.dwTime

def polygon(xs, ys):
    return QPolygonF([QPointF(a, b) for a, b in zip(xs.tolist(), ys.tolist())])


class Orb(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowFlags(
            Qt.WindowType.FramelessWindowHint
            | Qt.WindowType.WindowStaysOnTopHint
            | Qt.WindowType.Tool
            | Qt.WindowType.WindowDoesNotAcceptFocus
        )
        self.setAttribute(Qt.WidgetAttribute.WA_TranslucentBackground)
        self.setAttribute(Qt.WidgetAttribute.WA_ShowWithoutActivating)

        screen = QGuiApplication.primaryScreen()
        self.full = screen.geometry()
        self.avail = screen.availableGeometry()
        # one pixel shorter, so Windows does not treat it as a full-screen app
        self.full_rect = QRect(self.full.x(), self.full.y(),
                               self.full.width(), self.full.height() - 1)
        self.center_pt = (self.full.x() + self.full.width() / 2,
                          self.full.y() + self.full.height() / 2)
        self.r_big = min(self.full.width(), self.full.height()) * 0.20
        self.mini_x, self.mini_y = self.load_pos()

        # dots on a sphere
        i = np.arange(N_POINTS) + 0.5
        phi = np.arccos(1 - 2 * i / N_POINTS)
        theta = math.pi * (1 + 5 ** 0.5) * i
        self.X = np.cos(theta) * np.sin(phi)
        self.Y = np.sin(theta) * np.sin(phi)
        self.Z = np.cos(phi)

        self.mode = "hidden"     # hidden, center, to_mini, mini, hiding
        self.film = 0.0          # darkness of the screen film
        self.shown = 0.0         # fade in and out
        self.cx, self.cy = self.center_pt
        self.r = self.r_big
        self.speak_amt = 0.0
        self.level = 0.0
        self.rings = []
        self.last_ring = 0.0
        self.t0 = time.time()
        self.last = self.t0
        self.pop_time = 0.0
        self.baseline = 0
        self.drag = None

        self.timer = QTimer(self)
        self.timer.timeout.connect(self.tick)
        self.timer.start(80)

    # ----- position of the small sphere -----

    def clamp(self, x, y):
        x = max(self.avail.left() + HALF, min(self.avail.right() - HALF, x))
        y = max(self.avail.top() + HALF, min(self.avail.bottom() - HALF, y))
        return int(x), int(y)

    def load_pos(self):
        try:
            with open(POS_FILE, "r") as f:
                d = json.load(f)
            return self.clamp(d["x"], d["y"])
        except Exception:
            return self.clamp(self.avail.right() - HALF - 10,
                              self.avail.bottom() - HALF - 10)

    def save_pos(self):
        try:
            with open(POS_FILE, "w") as f:
                json.dump({"x": self.mini_x, "y": self.mini_y}, f)
        except Exception:
            pass

    # ----- modes -----

    def pop_center(self, now):
        was_hidden = (self.mode == "hidden")
        self.mode = "center"
        self.pop_time = now
        self.baseline = last_input_tick()
        self.setGeometry(self.full_rect)
        self.setCursor(Qt.CursorShape.ArrowCursor)
        if was_hidden:
            self.cx, self.cy = self.center_pt
            self.r = self.r_big * 0.6
            self.film = 0.0
            self.shown = 0.0
        self.show()
        self.raise_()

    def enter_mini(self):
        self.setGeometry(int(self.cx) - HALF, int(self.cy) - HALF, 2 * HALF, 2 * HALF)
        self.mode = "mini"
        self.setCursor(Qt.CursorShape.OpenHandCursor)

    # ----- one animation step -----

    def tick(self):
        now = time.time()
        dt = min(0.1, now - self.last)
        self.last = now
        t = now - self.t0
        state = ui.state

        awake = state != "sleep"
        if awake and self.mode in ("hidden", "hiding"):
            self.pop_center(now)
        elif (not awake) and self.mode in ("center", "to_mini", "mini"):
            self.mode = "hiding"

        if self.mode == "hidden":
            if ui.quit:
                QApplication.quit()
            return

        # speech animation
        speaking = (state == "speaking")
        self.speak_amt += ((1.0 if speaking else 0.0) - self.speak_amt) * min(1.0, dt * 6)
        if speaking:
            raw = (0.55 * abs(math.sin(t * 9.0) * math.sin(t * 3.7 + 0.8))
                   + 0.45 * abs(math.sin(t * 5.3 + 1.1)))
        else:
            raw = 0.0
        self.level += (raw - self.level) * min(1.0, dt * 12)

        # where should the sphere be?
        if self.mode == "center":
            tx, ty, tr, tf, ts = self.center_pt[0], self.center_pt[1], self.r_big, 1.0, 1.0
            if now - self.pop_time < GRACE:
                self.baseline = last_input_tick()
            elif last_input_tick() != self.baseline:
                self.mode = "to_mini"          # you used the keyboard or mouse
        elif self.mode == "to_mini":
            tx, ty, tr, tf, ts = self.mini_x, self.mini_y, R_SMALL, 0.0, 1.0
            if (self.film < 0.03 and abs(self.cx - tx) < 3
                    and abs(self.cy - ty) < 3 and abs(self.r - tr) < 2):
                self.enter_mini()
        elif self.mode == "mini":
            tx, ty, tr, tf, ts = self.x() + HALF, self.y() + HALF, R_SMALL, 0.0, 1.0
            self.cx, self.cy = tx, ty          # follows the window while you drag it
        else:  # hiding
            tx, ty, tr, tf, ts = self.cx, self.cy, self.r, 0.0, 0.0
            if self.shown < 0.02:
                self.hide()
                self.mode = "hidden"
                self.shown = 0.0
                self.film = 0.0
                self.rings = []
                self.timer.setInterval(80)
                return

        k = min(1.0, dt * 7)
        self.cx += (tx - self.cx) * k
        self.cy += (ty - self.cy) * k
        self.r += (tr - self.r) * k
        self.film += (tf - self.film) * min(1.0, dt * 5)
        self.shown += (ts - self.shown) * min(1.0, dt * 6)

        self.timer.setInterval(33 if self.mode in ("center", "to_mini") else 25)
        self.update()

    # ----- dragging the small sphere -----

    def mousePressEvent(self, e):
        if self.mode == "mini" and e.button() == Qt.MouseButton.LeftButton:
            self.drag = e.globalPosition().toPoint() - self.frameGeometry().topLeft()
            self.setCursor(Qt.CursorShape.ClosedHandCursor)

    def mouseMoveEvent(self, e):
        if self.drag is not None and self.mode == "mini":
            self.move(e.globalPosition().toPoint() - self.drag)

    def mouseReleaseEvent(self, e):
        if self.drag is not None:
            self.drag = None
            self.setCursor(Qt.CursorShape.OpenHandCursor)
            self.mini_x, self.mini_y = self.clamp(self.x() + HALF, self.y() + HALF)
            self.move(self.mini_x - HALF, self.mini_y - HALF)
            self.save_pos()

    def mouseDoubleClickEvent(self, e):
        # jump to the other bottom corner
        if self.mode == "mini":
            on_right = (self.x() + HALF) > self.avail.center().x()
            if on_right:
                x = self.avail.left() + HALF + 10
            else:
                x = self.avail.right() - HALF - 10
            y = self.avail.bottom() - HALF - 10
            self.mini_x, self.mini_y = self.clamp(x, y)
            self.move(self.mini_x - HALF, self.mini_y - HALF)
            self.save_pos()

    # ----- drawing -----

    def paintEvent(self, event):
        if self.mode == "hidden":
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.RenderHint.Antialiasing)

        # dark glass film over the screen
        if self.film > 0.01:
            p.setOpacity(self.shown)
            p.fillRect(self.rect(), QColor(4, 6, 12, int(185 * self.film)))

        # from here on we draw in screen positions
        p.translate(-self.x(), -self.y())
        cx, cy, R = self.cx, self.cy, self.r
        t = time.time() - self.t0

        # an almost invisible disc, so the small sphere can be grabbed with the mouse
        if self.mode == "mini":
            p.setOpacity(1.0)
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor(0, 0, 0, 1))
            p.drawEllipse(QPointF(cx, cy), R * 1.5, R * 1.5)

        p.setOpacity(self.shown)

        # soft glow behind the sphere
        if self.film > 0.02:
            g = QRadialGradient(QPointF(cx, cy), R * 2.4)
            g.setColorAt(0.0, QColor(70, 110, 170, int(70 * self.film)))
            g.setColorAt(1.0, QColor(70, 110, 170, 0))
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QBrush(g))
            p.drawEllipse(QPointF(cx, cy), R * 2.4, R * 2.4)

        self.draw_sphere(p, t, cx, cy, R)
        p.end()

    def draw_sphere(self, p, t, cx, cy, R):
        # How strong each wave size is (change these numbers to your taste)
        BIG_WAVE = 0.20
        MID_WAVE = 0.12
        SMALL_WAVE = 0.06

        s = self.speak_amt
        lv = self.level
        X, Y, Z = self.X, self.Y, self.Z

        # gentle movement all the time
        calm = np.sin(3.0 * X + t * 1.2) * np.sin(3.3 * Y - t * 0.9) * np.sin(2.7 * Z + t * 1.1)

        # three wave sizes, each pulsing at its own speed
        low = s * (0.35 + 0.65 * lv) * (0.6 + 0.4 * math.sin(t * 3.1))
        mid = s * (0.30 + 0.70 * lv) * (0.6 + 0.4 * math.sin(t * 5.7 + 1.0))
        high = s * (0.25 + 0.75 * lv) * (0.6 + 0.4 * math.sin(t * 8.3 + 2.0))

        big_wave = np.sin(1.7 * X + 1.2 * Z + t * 2.4) * np.sin(1.3 * Y - t * 1.9 + 0.7)
        mid_wave = np.sin(4.5 * X - t * 4.2) * np.sin(4.0 * Y + 3.0 * Z + t * 3.6)
        small_wave = np.sin(11.0 * Y - t * 9.0) * np.sin(9.0 * X + 8.0 * Z + t * 7.5)

        k = (1.0 + 0.02 * math.sin(t * 1.5) + 0.06 * calm
             + BIG_WAVE * low * big_wave
             + MID_WAVE * mid * mid_wave
             + SMALL_WAVE * high * small_wave
             + 0.03 * s * lv)
        k = np.clip(k, 0.7, 1.4)

        ang = t * 0.45
        ca, sa = math.cos(ang), math.sin(ang)
        x = (X * ca + Z * sa) * k
        z = (-X * sa + Z * ca) * k
        y = Y * k
        tilt = 0.35
        cb, sb = math.cos(tilt), math.sin(tilt)
        y2 = y * cb - z * sb
        z2 = y * sb + z * cb

        f = 1.0 / (1.0 - 0.15 * z2)
        px = cx + R * x * f
        py = cy + R * y2 * f

        rim = 1.0 - np.minimum(1.0, np.abs(z2))
        alpha = (30 + 215 * rim ** 1.8) * (0.65 + 0.35 * (z2 + 1.0) / 2.0)
        alpha = alpha * (1.0 + 0.25 * s)

        pen = QPen()
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setWidthF(max(1.3, R / 85.0))
        for lo, hi, a_val in ((0, 70, 55), (70, 130, 105), (130, 190, 160), (190, 9999, 230)):
            m = (alpha >= lo) & (alpha < hi)
            if not m.any():
                continue
            pen.setColor(QColor(225, 235, 255, a_val))
            p.setPen(pen)
            p.drawPoints(polygon(px[m], py[m]))

    def draw_rings(self, p, t, cx, cy, R):
        state = ui.state
        if state in ("speaking", "listening"):
            interval = 0.30 if state == "speaking" else 1.8
            if t - self.last_ring > interval:
                strength = 1.0 if state == "speaking" else 0.35
                self.rings.append((t, random.uniform(0, 6.28), strength))
                self.last_ring = t

        life = 1.7
        theta = np.linspace(0, 2 * math.pi, 181)
        width = max(1.2, R / 70.0)
        alive = []
        for born, seed, strength in self.rings:
            prog = (t - born) / life
            if prog >= 1.0:
                continue
            alive.append((born, seed, strength))

            radius = R * (1.04 + 1.0 * prog)
            amp = (0.012 + 0.05 * (0.4 + self.level) * (1.0 - 0.5 * prog)) * strength
            rr = radius * (1.0 + amp * np.sin(9 * theta + t * 6.0 + seed)
                           + 0.5 * amp * np.sin(15 * theta - t * 9.0 + seed))
            poly = polygon(cx + rr * np.cos(theta), cy + rr * np.sin(theta))

            fade = ((1.0 - prog) ** 1.4) * strength
            p.setBrush(Qt.BrushStyle.NoBrush)
            p.setPen(QPen(QColor(150, 190, 255, int(55 * fade)), width * 3.2))
            p.drawPolyline(poly)
            p.setPen(QPen(QColor(235, 242, 255, int(200 * fade)), width))
            p.drawPolyline(poly)
        self.rings = alive


# ---------- START ----------

def main():
    app = QApplication(sys.argv)
    orb = Orb()

    def stop(*args):
        ui.state = "sleep"
        ui.quit = True
    signal.signal(signal.SIGINT, stop)   # Ctrl + C closes Vision cleanly

    threading.Thread(target=engine_main, daemon=True).start()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()