import pyautogui
import time

def write_indefinitely(letter, duration_hours, interval=0.1):
   
    pyautogui.hotkey('win', 'r')  
    time.sleep(1)
    pyautogui.write('notepad')    
    pyautogui.press('enter')      
    time.sleep(1)                 

    end_time = time.time() + duration_hours * 3600  

    try:
        while time.time() < end_time:
            pyautogui.write(letter)  
            time.sleep(interval)     
    except KeyboardInterrupt:
        print("Script arrêté par l'utilisateur.")

write_indefinitely('a', duration_hours=4)  
