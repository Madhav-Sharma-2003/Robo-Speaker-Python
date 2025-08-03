import os
import win32com.client
if __name__ == "__main__":

    print("Welcome to Robo Speaker! Created by Madhav Sharma")
    speaker = win32com.client.Dispatch("SAPI.SpVoice")
    while True:
        x = input("Enter the text you want to speak (or type 'exit' to quit): ")
        if x.lower() == 'exit':
            speaker.Speak("Goodbye!")
            break   
        speaker.Speak(x)
