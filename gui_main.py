import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import json
import os
import threading
from pathlib import Path
from pst_period_splitter import OutlookPstSplitterEngine

CONFIG_FILE = "config.json"

def load_config():
    if os.path.exists(CONFIG_FILE):
        try:
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {
        "source_store_name": "user@example.com",
        "source_pst_path": "",
        "output_dir": str(Path.cwd() / "Output"),
        "split_mode": "year",
        "start_year": 2020,
        "end_year": 2025,
        "action": "copy",
        "dry_run": True,
        "max_pst_size_gb": 49.0,
        "exclude_folders": ["지운 편지함", "deleted items", "정크 메일", "junk email", "보낸 편지함", "sent items"]
    }

def save_config(config):
    with open(CONFIG_FILE, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=4, ensure_ascii=False)

class SplitterGUI(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Outlook PST Period Splitter")
        # 여백을 줄이기 위해 창 크기를 조금 더 콤팩트하게
        self.geometry("620x600")
        
        self.config_data = load_config()
        self.engine_instance = None
        self.create_widgets()
        self.load_ui_data()
        
        # 앱 종료 시 자동 저장 바인딩
        self.protocol("WM_DELETE_WINDOW", self.on_closing)
        
        # 시작 시 백업 경고창 예약
        self.after(500, self.show_backup_warning)

    def show_backup_warning(self):
        messagebox.showwarning(
            "필독: 데이터 백업 권장",
            "이 프로그램은 메일 데이터를 대량으로 복사하거나 이동하는 도구입니다.\n\n"
            "작업 중 예기치 않은 PC 꺼짐이나 오류로 인한 데이터 유실을 방지하기 위해, "
            "실제 '이동(Move)' 작업을 수행하시기 전에 반드시 원본 PST 파일을 안전한 곳에 백업해 두시기 바랍니다.\n\n"
            "※ 처음 사용 시에는 반드시 'Dry Run'을 체크하고 안전하게 테스트해 보시길 강력히 권장합니다!"
        )
        
    def on_closing(self):
        # 종료 전 현재 화면의 값들을 저장
        self.save_current_config(show_msg=False)
        self.destroy()
        
    def create_widgets(self):
        # 전체 프레임 여백 최소화
        main_frame = ttk.Frame(self, padding="5")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 1. 위치 설정 그룹
        grp_location = ttk.LabelFrame(main_frame, text=" 위치 설정 ")
        grp_location.pack(fill=tk.X, pady=2)
        
        ttk.Label(grp_location, text="원본 Store 이름:").grid(row=0, column=0, sticky=tk.W, padx=2, pady=1)
        self.src_store_var = tk.StringVar()
        ttk.Entry(grp_location, textvariable=self.src_store_var, width=65).grid(row=0, column=1, columnspan=2, sticky=tk.W, padx=2, pady=1)
        
        ttk.Label(grp_location, text="원본 PST 경로:").grid(row=1, column=0, sticky=tk.W, padx=2, pady=1)
        self.src_pst_var = tk.StringVar()
        ttk.Entry(grp_location, textvariable=self.src_pst_var, width=54).grid(row=1, column=1, sticky=tk.W, padx=2, pady=1)
        ttk.Button(grp_location, text="파일 선택", command=self.browse_source_pst, width=8).grid(row=1, column=2, sticky=tk.W, padx=2)
        
        ttk.Label(grp_location, text="출력 디렉토리:").grid(row=2, column=0, sticky=tk.W, padx=2, pady=1)
        out_frame = ttk.Frame(grp_location)
        out_frame.grid(row=2, column=1, columnspan=2, sticky=tk.W, padx=2, pady=1)
        self.out_dir_var = tk.StringVar()
        ttk.Entry(out_frame, textvariable=self.out_dir_var, width=54).pack(side=tk.LEFT, padx=(0, 2))
        ttk.Button(out_frame, text="찾아보기", command=self.browse_output, width=8).pack(side=tk.LEFT)
        
        # 2. 분할 및 작업 설정 그룹
        grp_settings = ttk.LabelFrame(main_frame, text=" 용량 관리 (아카이브) 설정 ")
        grp_settings.pack(fill=tk.X, pady=2)
        
        ttk.Label(grp_settings, text="보관 단위:").grid(row=0, column=0, sticky=tk.W, padx=2, pady=1)
        self.split_mode_var = tk.StringVar()
        
        self.split_mode_map = {
            "1년(12개월) 묶음": "year",
            "반기(6개월) 묶음": "half_year",
            "1개월 단위 묶음": "month"
        }
        self.split_mode_rev = {v: k for k, v in self.split_mode_map.items()}
        
        ttk.Combobox(grp_settings, textvariable=self.split_mode_var, values=list(self.split_mode_map.keys()), state="readonly", width=16).grid(row=0, column=1, sticky=tk.W, padx=2, pady=1)
        
        ttk.Label(grp_settings, text="대상 연도:").grid(row=0, column=2, sticky=tk.E, padx=2, pady=1)
        year_frame = ttk.Frame(grp_settings)
        year_frame.grid(row=0, column=3, sticky=tk.W, padx=2, pady=1)
        self.start_year_var = tk.StringVar()
        ttk.Entry(year_frame, textvariable=self.start_year_var, width=6).pack(side=tk.LEFT)
        ttk.Label(year_frame, text="~").pack(side=tk.LEFT, padx=2)
        self.end_year_var = tk.StringVar()
        ttk.Entry(year_frame, textvariable=self.end_year_var, width=6).pack(side=tk.LEFT)
        
        ttk.Label(grp_settings, text="작업 방식:").grid(row=1, column=0, sticky=tk.W, padx=2, pady=1)
        self.action_var = tk.StringVar()
        ttk.Combobox(grp_settings, textvariable=self.action_var, values=["copy", "move"], state="readonly", width=12).grid(row=1, column=1, sticky=tk.W, padx=2, pady=1)
        
        ttk.Label(grp_settings, text="최대 용량 (GB):").grid(row=1, column=2, sticky=tk.E, padx=2, pady=1)
        self.max_pst_size_var = tk.StringVar()
        ttk.Entry(grp_settings, textvariable=self.max_pst_size_var, width=6).grid(row=1, column=3, sticky=tk.W, padx=2, pady=1)
        
        # 3. 고급 옵션 그룹
        grp_adv = ttk.LabelFrame(main_frame, text=" 고급 옵션 ")
        grp_adv.pack(fill=tk.X, pady=2)
        
        self.dry_run_var = tk.BooleanVar()
        # 주의를 끄는 글자색 적용 (tk.Checkbutton 사용)
        tk.Checkbutton(grp_adv, text="Dry Run (실제 복사/이동 안 함 - 테스트용)", variable=self.dry_run_var, fg="#d9534f", font=("", 9, "bold")).grid(row=0, column=0, columnspan=2, sticky=tk.W, padx=2, pady=1)
        
        ttk.Label(grp_adv, text="제외 폴더:").grid(row=1, column=0, sticky=tk.W, padx=2, pady=1)
        self.excludes_var = tk.StringVar()
        ttk.Entry(grp_adv, textvariable=self.excludes_var, width=70).grid(row=1, column=1, sticky=tk.W, padx=2, pady=1)
        
        # 4. 실행 버튼 영역 (색상 차별화를 위해 표준 tk.Button 사용)
        btn_frame = tk.Frame(main_frame)
        btn_frame.pack(fill=tk.X, pady=4)
        
        self.btn_start = tk.Button(btn_frame, text="작업 시작", command=self.start_processing, bg="#0275d8", fg="white", font=("", 10, "bold"), width=15, relief=tk.FLAT)
        self.btn_start.pack(side=tk.LEFT, padx=(5, 5), pady=2)
        
        self.btn_stop = tk.Button(btn_frame, text="작업 중단", command=self.stop_processing, bg="#d9534f", fg="white", font=("", 10, "bold"), width=15, relief=tk.FLAT, state=tk.DISABLED)
        self.btn_stop.pack(side=tk.LEFT, padx=(0, 10), pady=2)
        
        btn_save = tk.Button(btn_frame, text="설정 저장", command=self.save_current_config, bg="#5cb85c", fg="white", font=("", 10, "bold"), width=10, relief=tk.FLAT)
        btn_save.pack(side=tk.LEFT, padx=0, pady=2)
        
        # 5. 프로그레스 바 및 로그 영역
        self.progress = ttk.Progressbar(main_frame, mode='indeterminate')
        self.progress.pack(fill=tk.X, pady=(2, 4))
        
        log_frame = ttk.Frame(main_frame)
        log_frame.pack(fill=tk.BOTH, expand=True)
        
        self.log_text = tk.Text(log_frame, state=tk.DISABLED, bg="#1e1e1e", fg="#d4d4d4", font=("Consolas", 9))
        self.log_text.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        
        scrollbar = ttk.Scrollbar(log_frame, command=self.log_text.yview)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        self.log_text.config(yscrollcommand=scrollbar.set)

    def browse_source_pst(self):
        file_path = filedialog.askopenfilename(title="원본 PST 선택", filetypes=[("Outlook PST Files", "*.pst"), ("All Files", "*.*")])
        if file_path:
            self.src_pst_var.set(file_path)

    def browse_output(self):
        dir_path = filedialog.askdirectory(initialdir=self.out_dir_var.get())
        if dir_path:
            self.out_dir_var.set(dir_path)

    def load_ui_data(self):
        self.src_store_var.set(self.config_data.get("source_store_name", ""))
        self.src_pst_var.set(self.config_data.get("source_pst_path", ""))
        self.out_dir_var.set(self.config_data.get("output_dir", ""))
        
        saved_mode = self.config_data.get("split_mode", "year")
        self.split_mode_var.set(self.split_mode_rev.get(saved_mode, "1년(12개월) 묶음"))
        
        self.start_year_var.set(str(self.config_data.get("start_year", 2020)))
        self.end_year_var.set(str(self.config_data.get("end_year", 2025)))
        self.action_var.set(self.config_data.get("action", "copy"))
        self.dry_run_var.set(self.config_data.get("dry_run", True))
        self.max_pst_size_var.set(str(self.config_data.get("max_pst_size_gb", 49.0)))
        
        excludes = self.config_data.get("exclude_folders", [])
        self.excludes_var.set(", ".join(excludes))

    def save_current_config(self, show_msg=True):
        excludes = [x.strip() for x in self.excludes_var.get().split(",") if x.strip()]
        
        selected_mode = self.split_mode_var.get()
        internal_mode = self.split_mode_map.get(selected_mode, "year")
        
        self.config_data.update({
            "source_store_name": self.src_store_var.get().strip(),
            "source_pst_path": self.src_pst_var.get().strip(),
            "output_dir": self.out_dir_var.get().strip(),
            "split_mode": internal_mode,
            "start_year": int(self.start_year_var.get() or 2020),
            "end_year": int(self.end_year_var.get() or 2025),
            "action": self.action_var.get(),
            "dry_run": self.dry_run_var.get(),
            "max_pst_size_gb": float(self.max_pst_size_var.get() or 49.0),
            "exclude_folders": excludes
        })
        save_config(self.config_data)
        if show_msg:
            messagebox.showinfo("저장", "설정이 저장되었습니다.")

    def log_message(self, msg: str):
        self.log_text.config(state=tk.NORMAL)
        self.log_text.insert(tk.END, msg + "\n")
        self.log_text.see(tk.END)
        self.log_text.config(state=tk.DISABLED)

    def thread_safe_log(self, msg: str):
        self.after(0, self.log_message, msg)

    def process_finished(self, success):
        self.btn_start.config(state=tk.NORMAL)
        self.btn_stop.config(state=tk.DISABLED, text="작업 중단")
        self.progress.stop()
        self.engine_instance = None
        
        is_move = self.action_var.get() == "move"
        is_dry_run = self.dry_run_var.get()
        
        if success:
            if is_move and not is_dry_run:
                msg = (
                    "작업이 성공적으로 완료되었습니다!\n\n"
                    "💡 [PST 용량 회수 관련 꿀팁]\n"
                    "메일을 다른 곳으로 '이동'했더라도 윈도우 탐색기에서 보이는 원본 PST 파일의 용량은 즉시 줄어들지 않습니다.\n\n"
                    "디스크 용량을 즉시 확보하시려면 Outlook에서 해당 [데이터 파일 속성] -> [고급]에 들어가 "
                    "'지금 압축(Compact Now)'을 실행하시거나, "
                    "PC가 한가할 때 Outlook이 백그라운드에서 자동으로 압축할 때까지 기다리시면 됩니다."
                )
                messagebox.showinfo("작업 완료 및 안내", msg)
            else:
                messagebox.showinfo("작업 완료", "모든 작업이 성공적으로 완료되었습니다!")
        else:
            messagebox.showinfo("작업 중단", "작업이 사용자에 의해 중단되었거나 오류로 멈췄습니다. 로그를 확인하세요.")

    def run_engine_thread(self):
        try:
            import pythoncom
            pythoncom.CoInitialize()
            
            excludes = [x.strip() for x in self.excludes_var.get().split(",") if x.strip()]
            
            selected_mode = self.split_mode_var.get()
            internal_mode = self.split_mode_map.get(selected_mode, "year")
            
            config = {
                "source_store_name": self.src_store_var.get().strip(),
                "source_pst_path": self.src_pst_var.get().strip(),
                "output_dir": self.out_dir_var.get().strip(),
                "split_mode": internal_mode,
                "start_year": int(self.start_year_var.get() or 2020),
                "end_year": int(self.end_year_var.get() or 2025),
                "action": self.action_var.get(),
                "dry_run": self.dry_run_var.get(),
                "max_pst_size_gb": float(self.max_pst_size_var.get() or 49.0),
                "exclude_folders": excludes,
                "date_field": "received",
                "include_non_mail_items": False
            }
            self.engine_instance = OutlookPstSplitterEngine(config, progress_callback=self.thread_safe_log)
            self.engine_instance.run()
            success = not getattr(self.engine_instance, "is_stop_requested", False)
        except Exception as e:
            self.thread_safe_log(f"[ERROR] {e}")
            success = False
        finally:
            try:
                import pythoncom
                pythoncom.CoUninitialize()
            except Exception:
                pass
            self.after(0, lambda: self.process_finished(success))

    def stop_processing(self):
        if self.engine_instance:
            self.btn_stop.config(state=tk.DISABLED, text="중단 중...")
            self.engine_instance.request_stop()

    def start_processing(self):
        if not self.src_store_var.get().strip() and not self.src_pst_var.get().strip():
            messagebox.showwarning("경고", "원본 Store 이름이나 PST 파일 경로 중 하나를 입력하세요.")
            return
            
        self.btn_start.config(state=tk.DISABLED)
        self.btn_stop.config(state=tk.NORMAL)
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)
        self.progress.start(10)
        
        t = threading.Thread(target=self.run_engine_thread, daemon=True)
        t.start()

if __name__ == "__main__":
    app = SplitterGUI()
    app.mainloop()
