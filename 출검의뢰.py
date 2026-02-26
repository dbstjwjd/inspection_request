import os
import subprocess
import time
import datetime
import sys

import pyautogui
import pyperclip
import win32com.client
import keyboard
import pandas as pd

pyautogui.FAILSAFE = True  # 마우스 좌상단 이동 시 긴급 중지
pyautogui.PAUSE = 0.05

# ──────────────────────────────────────────
# ★ 좌표 및 경로 설정
# ──────────────────────────────────────────

SAP_PATH       = r"C:\Program Files (x86)\SAP\FrontEnd\SAPgui\saplogon.exe"
EXCEL_TEMPLATE = r"C:\Users\jeong\Desktop\실적처리 및 출검의뢰\출검의뢰 양식.xls"

# SAP Logon 화면
SAP_SERVER_XY       = (653, 253)

# 생산계획 Table 화면
SAP_DATE_START_XY   = (956, 571)   # 시작일 입력창

# 내보내기 메뉴
SAP_EXPORT1_XY      = (1026, 457)   # 내보내기 상단 메뉴
SAP_EXPORT2_XY      = (1085, 481)   # 스프레드시트 항목

# ──────────────────────────────────────────
# 유틸
# ──────────────────────────────────────────
def sleep(ms: int):
    time.sleep(ms / 1000)

def click(xy: tuple, clicks: int = 1):
    pyautogui.click(xy[0], xy[1], clicks=clicks)

def get_date_range():
    now = datetime.datetime.now()
    today = now.strftime("%Y.%m.%d")
    if now.day >= 20:
        start = now.replace(day=1).strftime("%Y.%m.%d")
    else:
        if now.month == 1:
            prev = now.replace(year=now.year - 1, month=12, day=1)
        else:
            prev = now.replace(month=now.month - 1, day=1)
        start = prev.strftime("%Y.%m.%d")
    return start, today


# ──────────────────────────────────────────
# 1. SAP 로그인
# ──────────────────────────────────────────
import win32gui
import win32con

def wait_and_activate(title_keyword: str, timeout: int = 30) -> bool:
    deadline = time.time() + timeout
    while time.time() < deadline:
        found = []
        def callback(hwnd, results):
            if title_keyword in win32gui.GetWindowText(hwnd) and win32gui.IsWindowVisible(hwnd):
                results.append(hwnd)
        win32gui.EnumWindows(callback, found)
        if found:
            win32gui.ShowWindow(found[0], win32con.SW_RESTORE)
            win32gui.SetForegroundWindow(found[0])
            sleep(500)
            print(f"  창 활성화 완료: '{title_keyword}'")
            return True
        time.sleep(0.5)
    print(f"  ⚠ 창 못 찾음: '{title_keyword}'")
    return False


def sap_login():
    print("▶ SAP 실행 중...")
    subprocess.Popen(SAP_PATH)

    # SAP Logon 750 창 대기 및 활성화
    if not wait_and_activate("SAP Logon 750", timeout=30):
        raise RuntimeError("SAP Logon 창이 열리지 않음")

    click(SAP_SERVER_XY)
    sleep(4000)

    # 로그인 정보 입력
    pyautogui.write("pp60n", interval=0.05)
    pyautogui.press("tab")
    pyautogui.write("todtks11!", interval=0.05)
    pyautogui.press("enter")

    print("  SAP 로그인 완료")
    sleep(2000)


# ──────────────────────────────────────────
# 2. 생산계획 Table 실행 및 내보내기
# ──────────────────────────────────────────
def wait_sap_ready(timeout: int = 120):
    print("  SAP 로딩 대기 중...")
    time.sleep(2)
    deadline = time.time() + timeout

    CHECK_XY = (685, 477)

    while time.time() < deadline:
        pixel = pyautogui.pixel(CHECK_XY[0], CHECK_XY[1])
        if pixel == (56, 0, 0):
            print("  로딩 완료!")
            time.sleep(0.5)
            return True
        time.sleep(0.5)

    print("  ⚠ 로딩 타임아웃")
    return False

def run_production_table():
    print("▶ 생산계획 Table 실행 중...")

    pyautogui.write("Z01PP010")
    pyautogui.press("enter")
    sleep(3000)

    start_date, current_date = get_date_range()
    print(f"  조회 기간: {start_date} ~ {current_date}")

    click(SAP_DATE_START_XY)
    pyautogui.write(start_date, interval=0.05)
    sleep(1000)
    pyautogui.press("tab")
    sleep(500)
    pyautogui.write(current_date, interval=0.05)
    sleep(1000)

    pyautogui.press("f8")
    wait_sap_ready(timeout=120)
    sleep(1000)

    # 내보내기
    click(SAP_EXPORT1_XY)
    sleep(1000)
    click(SAP_EXPORT2_XY)
    sleep(3000)
    pyautogui.press("enter")
    sleep(3000)
    print("  Excel 내보내기 완료")


# ──────────────────────────────────────────
# 3. 필터 설정
# ──────────────────────────────────────────
def apply_filter_pandas():
    print("▶ 필터 설정 중...")
    file_path = r"C:\Users\jeong\Documents\SAP\SAP GUI\export.MHTML"

    df = pd.read_html(file_path, header=0)[0]
    print(f"  필터 전: {len(df)}행")
    print(f"  대기 타입: {df['대기'].dtype}")
    print(f"  대기 샘플: {df['대기'].head()}")

    df = df[(df['대기'] == 0) & (df['조립완료'] == 0) & (df['포장완료'] != 0)]
    print(f"  필터 후: {len(df)}행")

    if len(df) == 0:
        print("  ⚠ 조건에 맞는 데이터 없음, 종료")
        return None

    return df


# ──────────────────────────────────────────
# 4. 출검의뢰 양식 작성
# ──────────────────────────────────────────
def fill_excel_form(df):
    print("▶ 출검의뢰 양식 작성 중...")

    xl = win32com.client.Dispatch("Excel.Application")
    xl.Visible = True
    wb = xl.Workbooks.Open(EXCEL_TEMPLATE)
    sleep(2000)

    if not wait_and_activate("출검의뢰 양식", timeout=10):
        wait_and_activate("Excel", timeout=10)

    ws = wb.Sheets(1)

    # 기존 내용 삭제
    last_row_del = ws.UsedRange.Rows.Count
    if last_row_del > 1:
        ws.Range(f"A2:E{last_row_del}").ClearContents()

    today_str = datetime.datetime.now().strftime("%Y%m%d")

    for i, (_, row) in enumerate(df.iterrows()):
        excel_row = i + 2
        ws.Cells(excel_row, 1).Value = today_str
        ws.Cells(excel_row, 2).Value = today_str
        ws.Cells(excel_row, 3).Value = "101"
        ws.Cells(excel_row, 4).Value = row['Prd. Order']
        ws.Cells(excel_row, 5).Value = "1051"

    wb.Save()
    print(f"  {len(df)}행 입력 및 저장 완료")


# ──────────────────────────────────────────
# 5. 업로드
# ──────────────────────────────────────────
def upload():
    print("▶ 생산오더 입고 일괄처리 실행 중...")
    if not wait_and_activate("생산계획 Table 관리", timeout=15):
        if not wait_and_activate("SAP", timeout=10):
            print("  ⚠ SAP 창 활성화 실패, 계속 진행...")

    pyautogui.press("f3")
    sleep(2000)
    pyautogui.press("f3")
    sleep(1000)
    pyautogui.click(726, 361)
    sleep(1000)
    pyautogui.write("ZMMB021", interval=0.05)
    pyautogui.press("enter")
    sleep(2000)
    pyautogui.click(959, 506)
    sleep(1000)
    pyperclip.copy(r"C:\Users\jeong\Desktop\실적처리 및 출검의뢰\출검의뢰 양식.XLS")
    pyautogui.hotkey("ctrl", "v")
    pyautogui.press("f8")
    print("  출검의뢰 양식 업로드 완료")


def exit_program():
    print("\n종료합니다.")
    os._exit(0)

keyboard.add_hotkey("esc", exit_program)

# ──────────────────────────────────────────
# 메인
# ──────────────────────────────────────────
def main():
    print("=" * 45)
    print("  출검의뢰 매크로 시작")
    print("  ESC: 종료 / 마우스 좌상단: 긴급 중지")
    print("=" * 45)

    try:
        sap_login()
        run_production_table()
        df = apply_filter_pandas()
        if df is not None:
            fill_excel_form(df)
        upload()
        print("\n✅ 출검의뢰 매크로 완료!")

    except pyautogui.FailSafeException:
        print("\n⛔ 긴급 중지")
        sys.exit(1)
    except Exception as e:
        print(f"\n❌ 오류 발생: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)


if __name__ == "__main__":
    main()