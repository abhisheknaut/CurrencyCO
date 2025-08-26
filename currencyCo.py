import requests
import json
import win32com.client

# speaker code
engine= win32com.client.Dispatch('SAPI.SpVoice')

# FATCH API
url = f'https://api.freecurrencyapi.com/v1/latest?apikey=fca_live_yiZ14AOS7LusMxvsqa7hZgHFNAPGQVNae1bRNL3F'
r = requests.get(url)
jason = json.loads(r.text)

print("*************NOTICE CURRENCY WHICH IS CONVERTED FROM IS 'USD'****************")
while True:
    engine.speak("Enter a currency code in which you want to convert : ")

    user = input("Enter a currency code in which you want to convert : ")
    user2=int(input("Enter a amount which you want to convert : "))

    if(user in jason['data']):
        print(jason['data'][user]*user2)
        engine.speak(jason['data'][user]*user2)
    else:
        print("********OOPS, THERE IS NOT INFORMATION ABOUT THIS CURRENCY CODE SORRY FOR THAT,IF YOU WANT YOU CAN TRY ANOTHER CODE")
        engine.speak("OOPS, THERE IS NOT INFORMATION ABOUT THIS CURRENCY CODE SORRY FOR THAT,IF YOU WANT YOU CAN TRY ANOTHER CODE")

