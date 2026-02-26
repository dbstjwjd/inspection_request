import pyautogui
import time

time.sleep(3)  # 3초 안에 SAP 클릭해서 위치 확인
x, y = pyautogui.position()
print(f"마우스 위치: {x}, {y}")
print(f"픽셀 색상: {pyautogui.pixel(x, y)}")