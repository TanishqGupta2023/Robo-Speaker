import win32com.client as wincom

if __name__ == "__main__":
    print("Welcome to RoboSpeaker 1.1. Created by Tanishq")
    speak = wincom.Dispatch("SAPI.SpVoice")   
    while True:
        x = input("Enter what you want me to speak: ")
        if x.lower() == "q":
            break
        speak.Speak(x) 