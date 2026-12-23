import speech_recognition as sr
import pyttsx3

engine = pyttsx3.init()

def speak(text):
    engine.say(text)
    engine.runAndWait()

def listen():
    r = sr.Recognizer()
    with sr.Microphone() as source:
        print("Please wait, checking background noise...")
        r.adjust_for_ambient_noise(source, duration=1)
        print("Listening... speak now")
        audio = r.listen(source, timeout=8, phrase_time_limit=8)
    try:
        return r.recognize_google(audio)
    except sr.UnknownValueError:
        print("ERROR: I heard sound but could not understand it.")
    except sr.RequestError as e:
        print("ERROR: Internet or speech service problem:", e)
    return ""

speak("Hello, I am Vision. Say something.")
text = listen()
print("You said:", text)
if text:
    speak("You said " + text)
    