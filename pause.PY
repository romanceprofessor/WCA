import time
import random
import pandas as pd
import re
import threading
import tkinter as tk
from tkinter import scrolledtext, messagebox, simpledialog
from selenium import webdriver
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC

# ================= 계정 설정 =================
USER_ID = "fmsseko"
USER_PW = "B#0o3I6T4P"
# ==========================================

class ScraperApp:
    def __init__(self, root):
        self.root = root
        self.root.title("WCA SMART SCRAPER v3.2")
        self.root.geometry("900x850")
        self.root.configure(bg="#2D2D2D")

        # 제어 변수
        self.is_paused = False
        self.start_row = 1
        self.final_data = []
        self.driver = None
        self.wait = None

        # --- UI 구성 ---
        tk.Label(root, text="WCA DATA EXTRACTOR", font=("Segoe UI", 22, "bold"), 
                 bg="#2D2D2D", fg="#00A2ED").pack(pady=20)
        
        self.info_label = tk.Label(root, text="1. 자동 로그인을 먼저 진행하세요.", 
                                   fg="#FFD700", bg="#2D2D2D", font=("맑은 고딕", 11))
        self.info_label.pack(pady=5)

        # 버튼 프레임
        btn_frame = tk.Frame(root, bg="#2D2D2D")
        btn_frame.pack(pady=10)

        self.btn_login = tk.Button(btn_frame, text="1. 자동 로그인 시작", command=self.start_login_thread, 
                                   width=20, height=2, bg="#00A2ED", fg="white", 
                                   font=("맑은 고딕", 10, "bold"))
        self.btn_login.pack(side=tk.LEFT, padx=5)

        self.btn_start = tk.Button(btn_frame, text="2. 수집 시작", command=self.start_scraping_thread, 
                                   width=20, height=2, bg="#28A745", fg="white", 
                                   font=("맑은 고딕", 10, "bold"), state=tk.DISABLED)
        self.btn_start.pack(side=tk.LEFT, padx=5)

        self.btn_pause = tk.Button(btn_frame, text="일시정지", command=self.toggle_pause, 
                                   width=15, height=2, bg="#FFC107", fg="black", 
                                   font=("맑은 고딕", 10, "bold"), state=tk.DISABLED)
        self.btn_pause.pack(side=tk.LEFT, padx=5)

        # 로그 영역
        self.log_area = scrolledtext.ScrolledText(root, width=120, height=30, 
                                                 font=("Consolas", 10), bg="#1E1E1E", fg="#D4D4D4")
        self.log_area.pack(expand=True, fill="both", padx=30, pady=10)

    def log(self, message):
        timestamp = time.strftime("[%H:%M:%S] ")
        self.log_area.insert(tk.END, timestamp + message + "\n")
        self.log_area.see(tk.END)

    def save_current_data(self, is_final=False):
        """일시정지, 차단, 백업 상황에서 하나의 파일명으로 통합 저장"""
        if self.final_data:
            if is_final:
                filename = f"WCA_Success_from_{self.start_row}.xlsx"
            else:
                filename = f"WCA_Backup_from_{self.start_row}.xlsx"
            
            pd.DataFrame(self.final_data).to_excel(filename, index=False)
            self.log(f"[💾] 데이터 저장 완료: {filename} (현재 {len(self.final_data)}개)")

    def toggle_pause(self):
        self.is_paused = not self.is_paused
        if self.is_paused:
            self.log("[⏸] 일시정지 요청됨. 현재 업체 완료 후 통합 파일에 저장합니다.")
            self.btn_pause.config(text="수집 재개", bg="#28A745", fg="white")
            self.save_current_data() 
        else:
            self.log("[▶] 수집을 다시 시작합니다.")
            self.btn_pause.config(text="일시정지", bg="#FFC107", fg="black")

    def start_login_thread(self):
        self.btn_login.config(state=tk.DISABLED)
        threading.Thread(target=self.run_login_process, daemon=True).start()

    def run_login_process(self):
        options = Options()
        options.add_experimental_option("detach", True)
        options.add_argument("--disable-blink-features=AutomationControlled")
        options.add_argument(f"user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/{random.randint(120, 125)}.0.0.0 Safari/537.36")
        
        try:
            self.driver = webdriver.Chrome(options=options)
            self.wait = WebDriverWait(self.driver, 15)
            self.driver.get("https://www.wcaworld.com/Account/Login")
            
            self.wait.until(EC.element_to_be_clickable((By.ID, "usr"))).send_keys(USER_ID)
            self.driver.find_element(By.ID, "pwd").send_keys(USER_PW)
            self.driver.find_element(By.ID, "login-form-button").click()
            
            time.sleep(5)
            self.driver.get("https://www.wcaworld.com/Directory")
            self.log("[✔] 로그인 완료. 리스트 검색 후 '수집 시작'을 누르세요.")
            self.btn_start.config(state=tk.NORMAL)
        except Exception as e:
            self.log(f"[로그인 오류] {e}")
            self.btn_login.config(state=tk.NORMAL)

    def start_scraping_thread(self):
        ans = simpledialog.askinteger("시작 번호", "몇 번 업체부터 수집할까요?", initialvalue=1, minvalue=1)
        if ans is None: return
        self.start_row = ans
        self.btn_start.config(state=tk.DISABLED)
        self.btn_pause.config(state=tk.NORMAL)
        threading.Thread(target=self.run_main_scraping, daemon=True).start()

    def run_main_scraping(self):
        try:
            self.log("[*] 리스트 분석 중...")
            elements = self.driver.find_elements(By.XPATH, "//a[contains(@href, '/directory/members/')]")
            unique_urls = sorted(list(set([el.get_attribute("href") for el in elements if el.get_attribute("href")])))
            total = len(unique_urls)
            
            # 인덱스는 입력값보다 1 작게 설정 (컴퓨터는 0부터 세기 때문)
            i = self.start_row - 1
            
            self.log(f"[*] 요청하신 {self.start_row}번 업체부터 수집을 시작합니다. (총 {total}개 중)")

            while i < total:
                while self.is_paused:
                    time.sleep(1)

                # 엑셀 및 로그에 표시할 실제 번호
                display_no = i + 1 
                url = unique_urls[i]
                
                try:
                    self.driver.get(url)

                    # --- 정보가 나올 때까지 무한 새로고침 루프 ---
                    while True:
                        time.sleep(random.uniform(5, 7))

                        if "Restricted" in self.driver.title or "exceeding the limit" in self.driver.page_source:
                            self.log(f"[!!!] {display_no}번 차단 발생! 통합 파일 저장 후 5분 휴식...")
                            self.save_current_data()
                            time.sleep(300)
                            self.driver.refresh()
                            continue

                        def get_data():
                            def extract(labels):
                                for label in labels:
                                    try:
                                        res = self.driver.find_element(By.XPATH, f"//*[contains(text(), '{label}')]/following-sibling::*").text.strip()
                                        if res and "Login" not in res: return res
                                    except: continue
                                return "N/A"
                            
                            mail_f = extract(["Email:"])
                            found = re.findall(r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}', mail_f)
                            black = ["worldcargoalliance", "wcaworld.com", "wcaprojects", "ifc8.network", "elitegln.com"]
                            res_m = found[0] if found and not any(b in found[0].lower() for b in black) else "N/A"
                            
                            res_p = extract(["Phone:", "Tel:"])
                            res_c = extract(["Name:", "Contact:"])
                            return res_m, res_p, res_c

                        mail, phone, contact = get_data()

                        # 데이터가 하나라도 있으면 탈출, 없으면 새로고침 무한 반복
                        if mail != "N/A" or contact != "N/A":
                            break
                        else:
                            self.log(f"[{display_no}번] 정보 미출력 -> 나올 때까지 새로고침 중...")
                            self.driver.refresh()

                    # 데이터 확정 및 저장 (display_no를 사용하여 번호 동기화)
                    c_name = self.driver.title.split(" - ")[0].strip()
                    self.final_data.append({
                        "No": display_no, 
                        "COMPANY NAME": c_name, 
                        "EMAIL": mail,
                        "PHONE": phone, 
                        "CONTACT NAME": contact, 
                        "URL": url
                    })
                    
                    self.log(f"✅ [{display_no}/{total}] {c_name} 수집 성공")
                    i += 1 

                    if len(self.final_data) % 10 == 0:
                        self.save_current_data()

                except Exception as e:
                    self.log(f"[{display_no}번] 오류: {e}")
                    i += 1

            self.save_current_data(is_final=True)
            self.log("🎉 모든 수집이 완료되었습니다!")

        except Exception as e:
            self.log(f"[치명적 오류] {e}")
            self.save_current_data()
        finally:
            self.btn_start.config(state=tk.NORMAL)
            self.btn_pause.config(state=tk.DISABLED)

if __name__ == "__main__":
    root = tk.Tk()
    app = ScraperApp(root)
    root.mainloop()