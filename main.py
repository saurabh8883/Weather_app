import requests
import json
import time
import win32com.client as wincom





API_KEY = 'b0fa35e650784f1da38133714250810'

CITY = input("Enter City: ")

url = f"https://api.weatherapi.com/v1/current.json?key=b0fa35e650784f1da38133714250810&q={CITY}"


r = requests.get(url)
# print(r.text)
# print(type(r.text))
wdic = json.loads(r.text)
# print(wdic["current"]["temp_c"])

W = wdic["current"]["temp_c"]
print(W)



speak = wincom.Dispatch("SAPI.SpVoice")

text = f" say 'The current weather in {CITY} is {W} degrees Celsius."
speak.Speak(text)

# 3 second sleep
time.sleep(3)

text = "This text is read after 3 seconds"
speak.Speak(text)