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

WAKE_WORDS = ["vision", "visions", "vishon", "vishan", "fission", "pigeon"]
SLEEP_WORDS = ["goodbye", "good bye", "bye", "bye bye", "by by", "sleep", "go to sleep", "dismiss", "stop listening", "good night", "that's all", "thats all", "that will be all"]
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
    "You are Vision, a friendly voice assistant on the user's Windows laptop. "
    ""
    "Talk like a warm, natural person in a real conversation: use contractions, simple words "
    "and short sentences, and sometimes start with a small word like Sure, Alright, Got it or Hmm. "
    "Do not use the user's name. "
    "Your answers are spoken aloud, so reply in 1 to 3 short sentences. "
    "Never use lists, bullet points, markdown or emojis. "
    "If you are not sure about a fact, say you are not sure. "
    "Never guess names, winners, dates or numbers. "
    "Never read out web links or URLs. "
    "You can only talk. You cannot open, close, click, type, skip, minimize or control "
    "anything on the computer yourself, because other parts of the program do that. "
    "If the user asks for an action you were not given, say honestly that you cannot do "
    "that yet. Never say that you did something, or that you are doing it."
)

history = []  # remembers the recent chat


# ---------- SHARED STATE (the voice side tells the screen side what is happening) ----------

class UIState:
    state = "sleep"    # "sleep", "listening" or "speaking"
    quit = False

ui = UIState()


# ---------- VOICE OUT ----------

import asyncio
import hashlib
import re
import concurrent.futures

try:
    import edge_tts
except Exception:
    edge_tts = None

VOICE_NAME = "en-US-GuyNeural"   # natural voice. Others: en-IN-PrabhatNeural (male), en-US-AriaNeural, en-US-GuyNeural
VOICE_RATE = "+8%"                  # a little faster than normal. "+0%" is normal speed
INTERRUPTIBLE = True                # you can speak while Vision talks. False turns it off
BARGE_FACTOR = 2.2                  # higher = harder to interrupt
BARGE_MIN = 400                     # the lowest loudness that counts as you speaking
SPEAK_ON_WAKE = True                # say "Yes, Boss?" when you call Vision. False = a short beep

STARTUP_PHRASES = ["Good " + ("morning" if datetime.datetime.now().hour < 12 else "afternoon" if datetime.datetime.now().hour < 17 else "evening") + " sir, how may I help you?"]
WAKE_REPLIES = ["Yes sir?", "Yes sir go ahead.", "I'm listening sir.", "Yes?", "Go ahead sir."]
FILLERS = ["Sure, let me check.", "One second, checking.", "Alright, give me a moment.",
           "Okay, looking that up."]

CACHE_DIR = os.path.join(BASE, "voice_cache")
os.makedirs(CACHE_DIR, exist_ok=True)
pool = concurrent.futures.ThreadPoolExecutor(max_workers=4)
winmm = ctypes.windll.winmm

voice = None             # the old Windows voice (backup), created in the voice thread
mic_source = None        # the open microphone, set by the voice thread
stop_speaking = False    # becomes True when you interrupt Vision
barge_text = ""          # what you said while Vision was talking

LEAD_PHRASES = ["i mean to say", "i mean", "i said", "i want you to", "i want to",
                "can you please", "could you please", "can you", "could you", "would you",
                "please", "okay", "ok", "so", "now", "actually", "just", "hey", "then"]


def strip_lead(command):
    """Removes small starting words, so 'i mean pause the video' becomes 'pause the video'."""
    changed = True
    while changed:
        changed = False
        for p in LEAD_PHRASES:
            if command.startswith(p + " "):
                command = command[len(p) + 1:]
                changed = True
    return command.strip()


def clean_cache(days=7):
    cutoff = time.time() - days * 86400
    for name in os.listdir(CACHE_DIR):
        path = os.path.join(CACHE_DIR, name)
        try:
            if os.path.getmtime(path) < cutoff:
                os.remove(path)
        except Exception:
            pass


def clean_for_speech(text):
    text = re.sub(r"https?://\S+", "", text)
    for ch in ("*", "#", "`"):
        text = text.replace(ch, "")
    text = text.replace("_", " ")
    return " ".join(text.split())


def split_sentences(text):
    parts = re.split(r"(?<=[.!?])\s+", text)
    out = []
    for p in parts:
        if out and len(out[-1]) < 25:
            out[-1] += " " + p
        else:
            out.append(p)
    return [p for p in out if p.strip()]


def make_audio(text):
    """Makes the sound file for one sentence (or finds it in the cache). Returns the path."""
    key = hashlib.md5((VOICE_NAME + VOICE_RATE + text).encode("utf-8")).hexdigest()
    path = os.path.join(CACHE_DIR, key + ".mp3")
    if os.path.exists(path) and os.path.getsize(path) > 0:
        return path
    temp = path + "." + str(threading.get_ident()) + ".part"

    async def go():
        await edge_tts.Communicate(text, VOICE_NAME, rate=VOICE_RATE).save(temp)

    asyncio.run(go())
    os.replace(temp, path)
    return path


def preload_voice():
    """Saves the short, common phrases, so they play instantly."""
    if edge_tts is None:
        return
    phrases = (WAKE_REPLIES + FILLERS + [
        "Okay", "Playing", "Paused", "Okay, shutting down Vision.",
        "Okay, call me when you need me.", "Sorry, I can't do that yet."])
    for phrase in phrases:
        try:
            make_audio(phrase)
        except Exception as e:
            print("Voice preload problem:", e, flush=True)
            break


def mci(command, check=False):
    buf = ctypes.create_unicode_buffer(255)
    err = winmm.mciSendStringW(command, buf, 254, 0)
    if check and err != 0:
        raise RuntimeError("sound player error " + str(err))
    return buf.value


def rms(chunk):
    data = np.frombuffer(chunk, dtype=np.int16).astype(np.float32)
    if data.size == 0:
        return 0.0
    return float(np.sqrt(np.mean(data * data)))


class Barge:
    """Listens to the microphone while Vision talks, so you can interrupt."""

    def __init__(self, source):
        self.source = source
        self.frames = []
        self.count = 0
        self.echo = 0.0
        self.loud = 0
        self.level = 0.0
        self.limit = 0.0
        flush(source)

    def check(self):
        try:
            chunk = self.source.stream.read(self.source.CHUNK)
        except Exception:
            time.sleep(0.03)
            return False
        level = rms(chunk)
        self.level = level
        self.frames = (self.frames + [chunk])[-8:]
        self.count += 1
        if self.count <= 8:                 # learn how loud Vision's own voice is
            self.echo = max(self.echo, level)
            return False
        self.limit = max(BARGE_MIN, self.echo * BARGE_FACTOR)
        if level > self.limit:
            self.loud += 1
        else:
            self.loud = 0
            self.echo = max(self.echo * 0.995, level)
        return self.loud >= 4

    def capture(self):
        """You started talking: collect your whole sentence and turn it into text."""
        src = self.source
        frames = list(self.frames)
        chunk_sec = src.CHUNK / src.SAMPLE_RATE
        quiet = 0
        began = time.time()
        while time.time() - began < 10:
            chunk = src.stream.read(src.CHUNK)
            frames.append(chunk)
            if rms(chunk) > max(r.energy_threshold * 1.5, 200):
                quiet = 0
            else:
                quiet += 1
            if quiet * chunk_sec > 0.8:
                break
        audio = sr.AudioData(b"".join(frames), src.SAMPLE_RATE, src.SAMPLE_WIDTH)
        try:
            return r.recognize_google(audio).lower()
        except Exception:
            return ""


def play_file(path, barge):
    """Plays one sound file. Returns False if you interrupted."""
    alias = "vsnaudio"
    mci("close " + alias)
    mci('open "' + path + '" type mpegvideo alias ' + alias, check=True)
    mci("play " + alias, check=True)
    started = time.time()
    interrupted = False
    try:
        while time.time() - started < 90:
            mode = mci("status " + alias + " mode")
            if mode != "playing" and time.time() - started > 0.3:
                break
            if barge is not None:
                if barge.check():
                    interrupted = True
                    break
            else:
                time.sleep(0.03)
    finally:
        mci("stop " + alias)
        mci("close " + alias)
    return not interrupted


def speak_backup(text):
    """The old Windows voice, used only if the natural voice does not work."""
    try:
        voice.Speak(text, 16)
    except Exception as e:
        print("Voice error:", e, flush=True)


def say(text):
    global stop_speaking, barge_text
    text = clean_for_speech(text)
    if not text:
        return
    if edge_tts is None:
        speak_backup(text)
        return
    sentences = split_sentences(text)
    futures = [pool.submit(make_audio, s) for s in sentences]
    barge = Barge(mic_source) if (INTERRUPTIBLE and mic_source is not None) else None
    for i, fut in enumerate(futures):
        if stop_speaking:
            break
        try:
            path = fut.result(timeout=20)
            played = play_file(path, barge)
        except Exception as e:
            print("Natural voice problem:", e, flush=True)
            speak_backup(" ".join(sentences[i:]))
            break
        if not played:
            stop_speaking = True
            print("Interrupted (level", int(barge.level), "limit", int(barge.limit),
                  "). Listening...", flush=True)
            barge_text = barge.capture()
            print("You (while I was talking):", barge_text, flush=True)
            break
    if barge is not None and not stop_speaking:
        flush(mic_source)


def speak(text, show=True):
    print("Vision:", text, flush=True)
    if stop_speaking:
        return
    prev = ui.state
    if show and prev != "sleep":
        ui.state = "speaking"
    try:
        say(text)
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


def hear(source, timeout=5, limit=8, log_unclear=False):
    try:
        audio = r.listen(source, timeout=timeout, phrase_time_limit=limit)
    except sr.WaitTimeoutError:
        return ""
    try:
        return r.recognize_google(audio).lower()
    except sr.UnknownValueError:
        if log_unclear:
            print("Heard: (could not understand)", flush=True)
        return ""
    except sr.RequestError as e:
        print("Internet problem:", e, flush=True)
        return ""


def has_word(command, options):
    """True only for whole words or phrases (so 'quite' does not match 'quit')."""
    padded = " " + command + " "
    return any(" " + o + " " in padded for o in options)


def is_wake(text):
    return has_word(text, WAKE_WORDS)


def remove_wake_word(text):
    pattern = r"\b(" + "|".join(WAKE_WORDS) + r")\b"
    return " ".join(re.sub(pattern, " ", text).split())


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
    speak(random.choice(FILLERS))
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

import re
import urllib.parse
import urllib.request
import xml.etree.ElementTree as ET

NEWS_EDITION = "hl=en-IN&gl=IN&ceid=IN:en"   # India. For world news use "hl=en-US&gl=US&ceid=US:en"
NEWS_TOPICS = {"technology", "tech", "sports", "sport", "business", "cricket", "politics",
               "entertainment", "science", "health", "world", "india", "bollywood",
               "football", "movies", "economy", "education"}
NEWS_TIME_WORDS = ["latest", "today", "todays", "recent", "top", "current"]
NOT_NEWS = ["who won", "winner", "won", "score", "price", "weather", "release date"]
REFERENCE_WORDS = {"the", "first", "one", "it", "that", "this", "video", "videos", "trailer",
                   "result", "results", "in", "search", "top", "same", "again", "a"}


def fetch(url, timeout=8):
    req = urllib.request.Request(url, headers={
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/120.0 Safari/537.36",
        "Accept-Language": "en-US,en;q=0.9",
        "Cookie": "CONSENT=YES+1",
    })
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return resp.read()


def ask_once(prompt):
    """Ask the AI one question without adding it to the chat memory."""
    system = SYSTEM_PROMPT + " The current date and time is " + now_text() + "."
    try:
        reply = client.chat.completions.create(
            model=MODEL,
            messages=[{"role": "system", "content": system},
                      {"role": "user", "content": prompt}],
            max_completion_tokens=500,
        )
        return (reply.choices[0].message.content or "").strip()
    except Exception as e:
        print("AI error:", e, flush=True)
        return "Sorry, I could not reach my brain. Please check the internet or the key."


def google_news(query="", count=5):
    if query:
        url = ("https://news.google.com/rss/search?q=" + urllib.parse.quote_plus(query)
               + "&" + NEWS_EDITION)
    else:
        url = "https://news.google.com/rss?" + NEWS_EDITION
    try:
        root = ET.fromstring(fetch(url))
    except Exception as e:
        print("Google News error:", e, flush=True)
        return []
    items = []
    for it in root.iter("item"):
        title = (it.findtext("title") or "").strip()
        link = (it.findtext("link") or "").strip()
        if not title:
            continue
        source = ""
        if " - " in title:
            title, source = title.rsplit(" - ", 1)
        items.append({"title": title.split(" | ")[0].strip(), "source": source.strip(), "url": link})
        if len(items) >= count:
            break
    return items


def news_search(query, count=5):
    items = google_news(query, count)
    if len(items) >= 3:
        return items
    extra = []
    try:
        for n in DDGS().news(query or "top news", region=NEWS_REGION, max_results=count):
            extra.append({"title": n.get("title", ""), "source": n.get("source", ""),
                          "url": n.get("url", "")})
    except Exception as e:
        print("News search error:", e, flush=True)
    return extra if len(extra) > len(items) else items


def news_topic(command):
    skip = FILLER | set(NEWS_WORDS) | set(NEWS_TIME_WORDS)
    words = [w for w in command.replace("'", "").split() if w not in skip]
    return " ".join(words)


def read_headlines(command):
    global news_items, last_news
    topic = news_topic(command)
    speak(random.choice(FILLERS))
    items = news_search(topic)
    news_items = [i for i in items if i.get("title")][:5]
    last_news = 0
    if not news_items:
        return "Sorry, I could not find the news right now."
    speak("Here are the top headlines" + (" about " + topic if topic else "") + ".")
    for n, item in enumerate(news_items, start=1):
        print("   source:", item.get("source", ""), flush=True)
        speak("Number " + str(n) + ". " + item["title"])
    return "Say tell me more about a number, or open a number."


def find_number(words, loose=False):
    for i, w in enumerate(words):
        if w == "number" and i + 1 < len(words) and words[i + 1] in NUMBER_WORDS:
            return NUMBER_WORDS[words[i + 1]]
    for w in words:
        if w in ORDINALS:
            return ORDINALS[w]
    if loose:
        for w in words:
            if w in NUMBER_WORDS:        # also "to", "too", "for" (misheard numbers)
                return NUMBER_WORDS[w]
    return None


def news_follow_up(words):
    """Returns (action, number) when you talk about a headline."""
    if not news_items or "youtube" in words:
        return None
    if any(w in words for w in NEWS_WORDS) and "number" not in words:
        return None
    action = None
    if "open" in words:
        action = "open"
    elif any(w in words for w in ("more", "details", "detail", "explain", "read")):
        action = "details"
    if action is None:
        return None
    loose = len(words) <= 6 and any(w in words for w in ("open", "more", "details"))
    number = find_number(words, loose)
    if number is None and last_news and any(w in words for w in ("it", "that", "this")):
        number = last_news
    if number is None:
        return None
    if not (1 <= number <= len(news_items)):
        return ("missing", number) if "number" in words else None
    return action, number


def news_details(number):
    global last_news
    item = news_items[number - 1]
    last_news = number
    found = web_search(item["title"], 4)
    if not found:
        return "I could not find more details. Say open number " + str(number) + " to read it."
    prompt = ("Using ONLY the search results below, explain this news in simple words "
              "in 2 or 3 short sentences. Headline: " + item["title"]
              + "\n\nSearch results:\n" + found)
    return ask_once(prompt)


def open_news(number):
    global last_news
    item = news_items[number - 1]
    last_news = number
    webbrowser.open(item.get("url") or "https://news.google.com")
    return "Opening number " + str(number)


# ---------- YOUTUBE SKILL ----------

def youtube_topic(command):
    t = " " + command + " "
    words = ["can you", "could you", "please", "open", "in youtube", "on youtube", "youtube",
             "search for", "search", "play", "watch", "find", "show me", "the video",
             "a video", "video", "for me"]
    for _ in range(2):
        for w in words:
            t = t.replace(" " + w + " ", " ")
    tokens = t.split()
    while tokens and tokens[0] in ("and", "then", "for", "to", "me"):
        tokens.pop(0)
    return " ".join(tokens)


def youtube_results(topic):
    webbrowser.open("https://www.youtube.com/results?search_query="
                    + urllib.parse.quote_plus(topic))


def youtube_first_video(topic):
    """Reads the YouTube search page and returns (video id, title) of the first video."""
    try:
        page = fetch("https://www.youtube.com/results?search_query="
                     + urllib.parse.quote_plus(topic)).decode("utf-8", errors="ignore")
        m = re.search(r'"videoRenderer":\{"videoId":"([A-Za-z0-9_-]{11})"', page)
        if not m:
            return None
        vid = m.group(1)
        title = topic
        t = re.search(r'"videoRenderer":\{"videoId":"' + vid
                      + r'".*?"title":\{"runs":\[\{"text":"(.*?)"\}', page, re.S)
        if t:
            try:
                title = json.loads('"' + t.group(1) + '"')
            except Exception:
                title = t.group(1)
        return vid, title
    except Exception as e:
        print("YouTube page error:", e, flush=True)
        return None


# ---------- BROWSER CONTROL (full screen, play, pause) ----------

AUTO_FULLSCREEN = True      # open videos in full screen. Change to False to turn it off
KEYEVENTF_KEYUP = 0x0002


def press_key(vk, times=1):
    for _ in range(times):
        ctypes.windll.user32.keybd_event(vk, 0, 0, 0)
        ctypes.windll.user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)
        time.sleep(0.03)


def foreground_title():
    hwnd = ctypes.windll.user32.GetForegroundWindow()
    n = ctypes.windll.user32.GetWindowTextLengthW(hwnd)
    buf = ctypes.create_unicode_buffer(n + 1)
    ctypes.windll.user32.GetWindowTextW(hwnd, buf, n + 1)
    return buf.value


def youtube_in_front():
    return "youtube" in foreground_title().lower()


def fullscreen_when_ready():
    start = time.time()
    while time.time() - start < 15:
        if youtube_in_front():
            time.sleep(3.5)               # let the video page load
            if youtube_in_front():
                press_key(0x46)           # F = full screen
            return
        time.sleep(0.5)


def open_video(link):
    webbrowser.open(link + ("&" if "?" in link else "?") + "autoplay=1")
    if AUTO_FULLSCREEN:
        threading.Thread(target=fullscreen_when_ready, daemon=True).start()


def youtube_play(topic):
    found = youtube_first_video(topic)
    if found:
        vid, title = found
        open_video("https://www.youtube.com/watch?v=" + vid)
        return "Playing " + title.replace("|", ",")[:80]
    try:
        for v in DDGS().videos(topic + " youtube", max_results=8):
            link = v.get("content") or ""
            if "youtube.com/watch" in link or "youtu.be/" in link:
                open_video(link)
                return "Playing " + (v.get("title") or topic)[:80]
    except Exception as e:
        print("Video search error:", e, flush=True)
    youtube_results(topic)
    return "I could not pick a video, so I opened the search results."


def youtube_command(command):
    global last_youtube
    words = command.split()
    topic = youtube_topic(command)
    if last_youtube and (not topic or all(w in REFERENCE_WORDS for w in topic.split())):
        if topic or "play" in words or "watch" in words:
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

VK_SHIFT = 0x10
VK_MENU = 0x12      # the Alt key
VK_F4 = 0x73
VK_LWIN = 0x5B

BROWSER_TITLES = ("microsoft edge", "google chrome", "mozilla firefox",
                  "- brave", "- opera", "youtube")

AMOUNT_WORDS = {"zero": 0, "one": 1, "two": 2, "three": 3, "four": 4, "five": 5, "six": 6,
                "seven": 7, "eight": 8, "nine": 9, "ten": 10, "fifteen": 15, "twenty": 20,
                "thirty": 30, "forty": 40, "fifty": 50, "sixty": 60, "seventy": 70,
                "eighty": 80, "ninety": 90, "hundred": 100}

LEAD_WORDS = {"please", "can", "you", "could", "would", "kindly", "just", "vision",
              "hey", "ok", "okay", "now", "and", "then"}

ACTION_WORDS = {"close", "minimize", "minimise", "maximize", "maximise", "skip", "switch",
                "click", "scroll", "type", "download", "install", "delete", "shutdown",
                "restart", "open", "launch", "start", "refresh", "reload", "drag", "zoom"}

YES_WORDS = ["yes", "yeah", "yep", "sure", "confirm", "go ahead", "do it"]
NO_WORDS = ["no", "nope", "cancel", "never mind", "dont", "don't"]

PLAY_PHRASES = {"play", "resume", "continue", "unpause", "play video", "play the video",
                "play it", "resume video", "resume the video", "continue video",
                "continue the video"}
PAUSE_PHRASES = {"pause", "pause video", "pause the video", "pause it", "stop video",
                 "stop the video"}
FORWARD_PHRASES = {"forward", "skip", "skip it", "skip this", "skip video", "skip the video",
                   "skip forward", "skip ahead", "go forward", "fast forward"}
BACK_PHRASES = {"rewind", "go back", "back", "skip back", "go backward", "rewind the video"}
NEXT_VIDEO_PHRASES = {"next video", "play next video", "play the next video", "next one"}
MUTE_PHRASES = {"mute", "unmute", "mute it", "unmute it", "mute the video",
                "unmute the video"}

pending = None      # something Vision waits for your yes or no


STOP_PHRASES = {"stop", "stop it", "stop talking", "be quiet", "quiet", "enough",
                "hold on", "wait", "okay stop", "ok stop", "stop stop", "shut up"}


def press_combo(*vks):
    for vk in vks:
        ctypes.windll.user32.keybd_event(vk, 0, 0, 0)
    time.sleep(0.03)
    for vk in reversed(vks):
        ctypes.windll.user32.keybd_event(vk, 0, KEYEVENTF_KEYUP, 0)
    time.sleep(0.05)


def browser_in_front():
    title = foreground_title().replace("\u200b", "").lower()
    return any(b in title for b in BROWSER_TITLES)


def minimize_front():
    hwnd = ctypes.windll.user32.GetForegroundWindow()
    ctypes.windll.user32.ShowWindow(hwnd, 6)


def maximize_front():
    hwnd = ctypes.windll.user32.GetForegroundWindow()
    ctypes.windll.user32.ShowWindow(hwnd, 3)


def find_amount(words):
    for w in words:
        w = w.rstrip("%")
        if w.isdigit():
            return int(w)
    for w in words:
        if w in AMOUNT_WORDS:
            return AMOUNT_WORDS[w]
    return None


def lead_verb(words):
    for w in words:
        if w not in LEAD_WORDS:
            return w
    return ""


def set_volume(level):
    level = max(0, min(100, level))
    press_key(0xAE, 50)               # all the way down
    if level >= 2:
        press_key(0xAF, level // 2)   # every key press is 2 percent


def media_control(command, words):
    """Voice control for volume, a YouTube video, browser tabs and windows.
    Returns what Vision should say, or None when the command is not for this part."""
    global pending
    if len(words) > 9:
        return None

    def has(*options):
        return any(o in words for o in options)

    verb = lead_verb(words)
    amount = find_amount(words)

    # ----- laptop volume -----
    if command in MUTE_PHRASES:
        press_key(0xAD)
        return "Okay"
    if has("volume", "sound", "louder", "quieter") and has(
            "set", "make", "put", "turn", "change", "decrease", "increase", "raise",
            "lower", "reduce", "up", "down", "louder", "quieter", "to", "by"):
        up = has("up", "increase", "raise", "higher", "louder", "more")
        down = has("down", "decrease", "lower", "reduce", "quieter", "less")
        if "by" in words and amount is not None and (up or down):
            press_key(0xAF if up else 0xAE, max(1, amount // 2))
            return "Volume up" if up else "Volume down"
        if amount is not None and 0 <= amount <= 100:
            set_volume(amount)
            return "Volume set to about " + str(amount) + " percent"
        if up:
            press_key(0xAF, 5)
            return "Volume up"
        if down:
            press_key(0xAE, 5)
            return "Volume down"
        return None

    # ----- skip forward or back by some seconds or minutes -----
    unit_min = has("minute", "minutes", "min", "mins")
    unit_sec = has("second", "seconds", "sec", "secs")
    if (unit_min or unit_sec) and amount is not None and has(
            "skip", "forward", "forwards", "ahead", "rewind", "back", "backward", "backwards"):
        backward = has("rewind", "back", "backward", "backwards")
        if not youtube_in_front():
            return "I can only control a YouTube video that is in front of you."
        seconds = amount * (60 if unit_min else 1)
        presses = max(1, min(30, round(seconds / 10)))
        press_key(0x4A if backward else 0x4C, presses)
        return ("Going back " if backward else "Skipping ahead ") + str(presses * 10) + " seconds"

    # ----- the YouTube video itself -----
    full = (has("full") and has("screen")) or has("fullscreen")
    key = None
    reply = ""
    if command in PLAY_PHRASES:
        key, reply = 0x4B, "Playing"          # K = play or pause
    elif command in PAUSE_PHRASES:
        key, reply = 0x4B, "Paused"
    elif full and len(words) <= 5:
        key, reply = 0x46, "Okay"             # F = full screen on or off
    elif command in FORWARD_PHRASES:
        key, reply = 0x4C, "Skipping ahead 10 seconds"   # L = 10 seconds forward
    elif command in BACK_PHRASES:
        key, reply = 0x4A, "Going back 10 seconds"       # J = 10 seconds back
    elif command in NEXT_VIDEO_PHRASES:
        if not youtube_in_front():
            return "I can only control a YouTube video that is in front of you."
        press_combo(VK_SHIFT, 0x4E)           # Shift + N = next video
        return "Next video"
    if key is not None:
        if not youtube_in_front():
            if command in PLAY_PHRASES and last_youtube:
                return youtube_play(last_youtube)
            return "I can only control a YouTube video that is in front of you."
        press_key(key)
        return reply

    # ----- windows -----
    if verb in ("minimize", "minimise"):
        minimize_front()
        return "Minimized"
    if verb in ("maximize", "maximise"):
        maximize_front()
        return "Maximized"
    if command in ("show desktop", "show the desktop", "go to desktop"):
        press_combo(VK_LWIN, 0x44)
        return "Showing the desktop"

    # ----- bring back a closed tab -----
    if has("undo", "reopen", "restore", "bring") and has("tab", "tabs", "window"):
        if not browser_in_front():
            return "I can only do that in a browser that is in front of you."
        press_combo(0x11, VK_SHIFT, 0x54)     # Ctrl + Shift + T
        return "Brought the tab back"

    # ----- browser tabs and windows -----
    if verb == "close":
        if not browser_in_front():
            return "I can only close tabs and windows of a browser that is in front of you."
        if has("all", "every", "tabs", "window", "browser", "edge", "chrome", "firefox"):
            pending = "close_window"
            return "Do you want me to close this whole browser window? Say yes or no."
        if has("tab"):
            press_combo(0x11, 0x57)           # Ctrl + W
            return "Closed the tab"
        return "Say close this tab, or close this window."
    if has("tab") and (has("new") or has("next", "switch", "previous", "last")):
        if not browser_in_front():
            return "I can only do that in a browser that is in front of you."
        if has("new"):
            press_combo(0x11, 0x54)           # Ctrl + T
            return "New tab"
        if has("previous", "last", "back"):
            press_combo(0x11, VK_SHIFT, 0x09) # Ctrl + Shift + Tab
            return "Previous tab"
        press_combo(0x11, 0x09)               # Ctrl + Tab
        return "Next tab"
    if verb in ("refresh", "reload"):
        if not browser_in_front():
            return "I can only refresh a browser page that is in front of you."
        press_key(0x74)                       # F5
        return "Refreshing"
    if verb == "scroll":
        if has("down"):
            press_key(0x22)                   # Page Down
            return "Scrolling down"
        if has("up"):
            press_key(0x21)                   # Page Up
            return "Scrolling up"
    return None


# ---------- OPEN APPS, WEBSITES AND FOLDERS ----------

import difflib
import shutil
import subprocess

OPEN_VERBS = ("open", "launch", "start", "run")
FILLER_WORDS = {"the", "my", "app", "application", "program", "software", "folder",
                "please", "for", "me", "up", "a", "an", "to", "window", "windows"}

APPS = {
    "notepad": "notepad.exe",
    "calculator": "calc.exe",
    "paint": "mspaint.exe",
    "command prompt": "cmd.exe",
    "terminal": "wt.exe",
    "powershell": "powershell.exe",
    "task manager": "taskmgr.exe",
    "file explorer": "explorer.exe",
    "explorer": "explorer.exe",
    "settings": "ms-settings:",
    "control panel": "control.exe",
    "snipping tool": "snippingtool.exe",
    "camera": "microsoft.windows.camera:",
    "photos": "ms-photos:",
    "clock": "ms-clock:",
    "store": "ms-windows-store:",
    "microsoft store": "ms-windows-store:",
    "edge": "msedge.exe",
    "microsoft edge": "msedge.exe",
    "chrome": "chrome.exe",
    "google chrome": "chrome.exe",
    "firefox": "firefox.exe",
    "word": "winword.exe",
    "microsoft word": "winword.exe",
    "excel": "excel.exe",
    "microsoft excel": "excel.exe",
    "powerpoint": "powerpnt.exe",
    "microsoft powerpoint": "powerpnt.exe",
    "vs code": "code",
    "visual studio code": "code",
}

SITES = {
    "google": "https://www.google.com",
    "gmail": "https://mail.google.com",
    "github": "https://github.com",
    "linkedin": "https://www.linkedin.com",
    "whatsapp web": "https://web.whatsapp.com",
    "google maps": "https://maps.google.com",
    "maps": "https://maps.google.com",
    "google drive": "https://drive.google.com",
    "drive": "https://drive.google.com",
    "wikipedia": "https://www.wikipedia.org",
    "instagram": "https://www.instagram.com",
    "claude": "https://claude.ai",
}

FOLDERS = {
    "downloads": "shell:Downloads",
    "documents": "shell:Personal",
    "desktop": "shell:Desktop",
    "pictures": "shell:My Pictures",
    "music": "shell:My Music",
    "videos": "shell:My Video",
}

APP_INDEX = {}      # app name -> how to open it, read from your Start Menu


def squash(text):
    return re.sub(r"[^a-z0-9]", "", text.lower())


def load_apps():
    """Reads the list of apps from your Start Menu (runs in the background)."""
    roots = [
        os.path.join(os.environ.get("ProgramData", ""), "Microsoft", "Windows", "Start Menu", "Programs"),
        os.path.join(os.environ.get("APPDATA", ""), "Microsoft", "Windows", "Start Menu", "Programs"),
    ]
    skip = ("uninstall", "readme", "release notes", "license", "documentation", "website", "help")
    for root in roots:
        for folder, _dirs, files in os.walk(root):
            for f in files:
                if not f.lower().endswith(".lnk"):
                    continue
                name = f[:-4].lower()
                if any(s in name for s in skip):
                    continue
                APP_INDEX[name] = os.path.join(folder, f)
    try:
        out = subprocess.run(
            ["powershell", "-NoProfile", "-Command",
             "[Console]::OutputEncoding=[Text.Encoding]::UTF8; Get-StartApps | ConvertTo-Json -Compress"],
            capture_output=True, text=True, encoding="utf-8", timeout=30,
            creationflags=0x08000000).stdout
        data = json.loads(out)
        if isinstance(data, dict):
            data = [data]
        for item in data:
            name = (item.get("Name") or "").lower()
            app_id = item.get("AppID") or ""
            if name and app_id and name not in APP_INDEX:
                APP_INDEX[name] = "shell:AppsFolder\\" + app_id
    except Exception as e:
        print("Store apps list problem:", e, flush=True)
    print("Found", len(APP_INDEX), "apps in the Start Menu", flush=True)


def launch(target):
    """Opens an app, a link or a folder. Returns True if it worked."""
    try:
        if target.lower().startswith("shell:"):
            subprocess.Popen(["explorer.exe", target])
            return True
        os.startfile(target)
        return True
    except OSError:
        pass
    path = shutil.which(target)
    if path:
        try:
            os.startfile(path)
            return True
        except OSError:
            pass
    return False


def find_target(spoken):
    """Finds what you asked for. Returns (kind, name, target) or None."""
    key = squash(spoken)
    if len(key) < 3:
        return None
    for name, target in APPS.items():
        if squash(name) == key:
            return ("app", name, target)
    for name, url in SITES.items():
        if squash(name) == key:
            return ("site", name, url)
    for name, shell in FOLDERS.items():
        if key == squash(name) or key + "s" == squash(name):
            return ("folder", name, shell)

    menu = {squash(n): n for n in APP_INDEX}
    if key in menu:
        n = menu[key]
        return ("app", n, APP_INDEX[n])
    hits = [s for s in menu if key in s]
    if hits and len(key) >= 4:
        n = menu[min(hits, key=len)]
        return ("app", n, APP_INDEX[n])

    names = list(menu.keys()) + [squash(n) for n in APPS] + [squash(n) for n in SITES]
    close = difflib.get_close_matches(key, names, n=1, cutoff=0.78)
    if close and close[0] != key:
        return find_target(close[0])
    return None


def open_things(words):
    verb = lead_verb(words)
    rest = words[words.index(verb) + 1:]
    spoken = " ".join(w for w in rest if w not in FILLER_WORDS)
    if not spoken:
        return "What should I open?"
    found = find_target(spoken)
    if not found:
        return "Sorry, I could not find " + spoken + " on this laptop."
    kind, name, target = found
    shown = name.title()
    try:
        if kind == "site":
            webbrowser.open(target)
        elif kind == "folder":
            subprocess.Popen(["explorer.exe", target])
        elif not launch(target):
            key = squash(name)
            alt = next((p for n, p in APP_INDEX.items() if key in squash(n)), None)
            if not (alt and launch(alt)):
                return "I could not open " + shown + ". It may not be installed."
        return "Opening " + shown
    except Exception as e:
        print("Open problem:", e, flush=True)
        return "Sorry, I could not open " + shown + "."


def handle(command):
    """Returns 'ok', 'sleep' or 'quit'."""
    global pending
    words = command.split()

    # answer to "Do you want me to close...?"
    if pending:
        action = pending
        pending = None
        if has_word(command, YES_WORDS):
            if action == "close_window" and browser_in_front():
                speak("Closing the window.")
                press_combo(VK_MENU, VK_F4)
            else:
                speak("I can only close a browser window that is in front of you.")
            return "ok"
        if has_word(command, NO_WORDS):
            speak("Okay, I will leave it open.")
            return "ok"

    if command in STOP_PHRASES:
        return "ok"

    reply = media_control(command, words)
    if reply is not None:
        speak(reply)
        return "ok"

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
    topic_news = (has_word(command, NEWS_TIME_WORDS)
                  and any(w in NEWS_TOPICS for w in words)
                  and len(words) <= 8 and not has_word(command, NOT_NEWS))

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
        if action == "missing":
            speak("I only have " + str(len(news_items)) + " headlines.")
        elif action == "open":
            speak(open_news(number))
        else:
            speak(news_details(number))
    elif "youtube" in words or command.startswith("play "):
        speak(youtube_command(command))
    elif (has_word(command, NEWS_WORDS) and len(words) <= 10) or topic_news:
        speak(read_headlines(command))
    elif lead_verb(words) in OPEN_VERBS:
        speak(open_things(words))
    elif has_word(command, SEARCH_TRIGGERS):
        speak(ask_with_search(command))
    elif lead_verb(words) in ACTION_WORDS:
        speak("Sorry, I can't do that yet.")
    else:
        speak(ask_ai(command))
    return "ok"


# ---------- SESSION: talk without the wake word ----------

def session(source, command):
    """After the wake word. Returns False if Vision should quit."""
    global stop_speaking, barge_text
    last_activity = time.time()
    while True:
        if command:
            stop_speaking = False
            barge_text = ""
            result = handle(strip_lead(command))
            if result == "quit":
                return False
            if result == "sleep":
                beep_sleep()
                return True
            last_activity = time.time()

            if barge_text:                        # you spoke while Vision was talking
                command = remove_wake_word(barge_text)
                barge_text = ""
                stop_speaking = False
                if command:
                    print("You:", command, flush=True)
                    continue
            else:
                flush(source)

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
    global voice, mic_source, stop_speaking, barge_text
    try:
        pythoncom.CoInitialize()
        voice = win32com.client.Dispatch("SAPI.SpVoice")
        voice.Rate = 1  # a little faster than normal

        wait_for_internet()
        clean_cache()
        with sr.Microphone() as source:   # the microphone stays open all the time
            mic_source = source
            threading.Thread(target=preload_voice, daemon=True).start()
            threading.Thread(target=load_apps, daemon=True).start()
            speak(random.choice(STARTUP_PHRASES), show=False)
            flush(source)
            running = True
            while running:
                heard = hear(source, timeout=5, limit=4, log_unclear=True)
                if not heard:
                    continue
                print("Heard:", heard, flush=True)
                if not is_wake(heard):
                    continue

                command = remove_wake_word(heard)
                stop_speaking = False
                barge_text = ""
                ui.state = "listening"      # the sphere pops up
                if not command:
                    if SPEAK_ON_WAKE:
                        speak(random.choice(WAKE_REPLIES))
                        if barge_text:      # you talked over "Yes, Boss?"
                            command = remove_wake_word(barge_text)
                            barge_text = ""
                            stop_speaking = False
                        else:
                            flush(source)
                    else:
                        beep_wake()
                        flush(source)
                running = session(source, command)
                ui.state = "sleep"          # the sphere fades away
    except Exception:
        traceback.print_exc()
    finally:
        mic_source = None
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