"""
마우스 좌표 확인 도구
- 마우스를 움직이면 실시간으로 좌표 출력
- 클릭하면 해당 좌표 고정 저장
- ESC 또는 Q 누르면 종료
"""

import pyautogui
import keyboard
import time
from pynput import mouse

saved = []

print("=" * 40)
print("  마우스 좌표 확인 도구")
print("  마우스를 원하는 위치로 이동하세요")
print("  클릭: 좌표 저장")
print("  ESC / Q: 종료")
print("=" * 40)

def on_click(x, y, button, pressed):
    if pressed:
        saved.append((x, y))
        print(f"  📌 저장됨 #{len(saved):02d}  →  x={x}, y={y}")

# 마우스 클릭 리스너
listener = mouse.Listener(on_click=on_click)
listener.start()

try:
    while True:
        x, y = pyautogui.position()
        print(f"  현재 좌표: x={x:4d}, y={y:4d}", end="\r")
        time.sleep(0.05)

        if keyboard.is_pressed("esc") or keyboard.is_pressed("q"):
            break

except KeyboardInterrupt:
    pass

finally:
    listener.stop()
    print("\n\n" + "=" * 40)
    print(f"  저장된 좌표 목록 ({len(saved)}개)")
    print("=" * 40)
    for i, (x, y) in enumerate(saved, 1):
        print(f"  #{i:02d}  x={x}, y={y}")
    print("=" * 40)
    print("종료")