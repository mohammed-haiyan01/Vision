from dotenv import load_dotenv
load_dotenv()

import os
import time
import datetime
import subprocess
import webbrowser
import speech_recognition as sr
from groq import Groq

# If you get a "model not found" error, pick a current model on console.groq.com
MODEL = "openai/gpt-oss-120b"

client = Groq()  # reads GROQ_API_KEY from the .env file

def speak(text):
    print("Vision:", text)
    # The text travels in a variable, so no special character can break it
    env = dict(os.environ)
    env["VISION_TEXT"] = text
    ps = (
        "Add-Type -AssemblyName System.Speech; "
        "(New-Object System.Speech.Synthesis.SpeechSynthesizer).Speak($env:VISION_TEXT)"
    )
    try:
        subprocess.run(["powershell", "-NoProfile", "-Command", ps], env=env)
    except Exception as e:
        print("Voice error:", e)

r = sr.Recognizer()
r.energy_threshold = 120          # lower number = more sensitive microphone
r.dynamic_energy_threshold = False

WAKE_WORDS = ["vision"]
EXIT_WORDS = ["exit", "goodbye", "good bye", "bye"]

SYSTEM_PROMPT = (
    "You are Vision, a friendly voice assistant. Your answers are spoken aloud, "
    "so reply in plain simple words, in 1 to 3 short sentences. "
    "Never use lists, bullet points, markdown or emojis."
)

history = []  # remembers the recent chat

def ask_ai(question):
    history.append({"role": "user", "content": question})
    try:
        reply = client.chat.completions.create(
            model=MODEL,
            messages=[{"role": "system", "content": SYSTEM_PROMPT}] + history[-10:],
            max_completion_tokens=500,
        )
        answer = (reply.choices[0].message.content or "").strip()
        history.append({"role": "assistant", "content": answer})
        return answer
    except Exception as e:
        print("AI error:", e)
        history.pop()
        return "Sorry, I could not reach my brain. Please check the internet or the key."

def hear(timeout=5, limit=6):
    with sr.Microphone() as source:
        try:
            audio = r.listen(source, timeout=timeout, phrase_time_limit=limit)
            return r.recognize_google(audio).lower()
        except sr.WaitTimeoutError:
            return ""
        except sr.UnknownValueError:
            return ""
        except sr.RequestError as e:
            print("Internet problem:", e)
            return ""

def remove_wake_word(text):
    for w in WAKE_WORDS:
        text = text.replace(w, "")
    return text.strip()

def handle(command):
    """Returns False when Vision should stop."""
    if not command:
        return True

    words = command.split()

    if any(word in command for word in EXIT_WORDS):
        speak("Goodbye")
        return False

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
    else:
        speak(ask_ai(command))
    return True

def conversation(first_command):
    """Handles the command, then keeps listening for follow-up questions."""
    running = handle(first_command)
    while running:
        print("Listening for a follow-up...")
        follow = remove_wake_word(hear(timeout=6, limit=10))
        if not follow:
            break  # silence: go back to waiting for the wake word
        print("Follow-up:", follow)
        running = handle(follow)
    return running

speak("Vision is ready")
running = True

try:
    while running:
        print("Waiting for wake word...")
        heard = hear()
        if not heard:
            continue
        print("Heard:", heard)

        if any(w in heard for w in WAKE_WORDS):
            command = remove_wake_word(heard)
            if not command:
                speak("Yes?")
                time.sleep(0.5)
                command = hear(timeout=6, limit=8)
                if not command:
                    command = hear(timeout=4, limit=8)  # one more try
            print("Command:", command)
            running = conversation(command)
except KeyboardInterrupt:
    print("\nVision stopped.")