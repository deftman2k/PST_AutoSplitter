"""
Outlook PST Period Splitter Engine (Refactored)

이 스크립트는 GUI 모듈(`gui_main.py`)에서 호출되거나 단독으로 실행될 수 있도록 작성되었습니다.
- SQLite 데이터베이스 연동 (중복 방지 및 이어하기)
- Items.Restrict를 통한 속도 최적화
- 폴더 제외 기능
- 대상 PST 10GB 용량 제한에 따른 파일 분할 기능
"""

from __future__ import annotations

import argparse
import json
import os
import re
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple, Callable

try:
    import win32com.client  # type: ignore
except ImportError:
    print("pywin32가 필요합니다. PowerShell에서 `pip install pywin32` 실행 후 다시 시도하세요.")
    raise

from database import PstDatabase

OL_STORE_UNICODE = 2
OL_MAIL_ITEM_CLASS = 43

class Period:
    def __init__(self, name: str, start: datetime, end: datetime):
        self.name = name
        self.start = start
        self.end = end

class OutlookPstSplitterEngine:
    def __init__(self, config: Dict[str, Any], progress_callback: Optional[Callable[[str], None]] = None):
        self.config = config
        self.output_dir = Path(config["output_dir"])
        self.output_dir.mkdir(parents=True, exist_ok=True)
        
        self.action = config.get("action", "copy").lower()
        if self.action not in ("copy", "move"):
            raise ValueError('action은 "copy" 또는 "move"만 가능합니다.')

        self.dry_run = bool(config.get("dry_run", True))
        self.date_field = config.get("date_field", "received").lower()
        self.include_non_mail_items = bool(config.get("include_non_mail_items", False))
        self.max_items_per_run = int(config.get("max_items_per_run", 0) or 0)
        
        # PST 파일 크기 제한 (기본값 49GB, Outlook 안전 권장 한도 내)
        self.max_pst_size_bytes = float(config.get("max_pst_size_gb", 49.0)) * 1024 * 1024 * 1024
        
        # 특정 폴더 제외 (소문자로 저장하여 대소문자 무시 비교)
        excludes = config.get("exclude_folders", ["지운 편지함", "deleted items", "정크 메일", "junk email", "보낸 편지함", "sent items"])
        self.exclude_folders = {f.lower() for f in excludes}

        self.outlook = win32com.client.Dispatch("Outlook.Application")
        self.ns = self.outlook.GetNamespace("MAPI")
        
        self.db = PstDatabase(str(self.output_dir / "history.db"))
        self.session_id = self.db.start_session()
        
        self.progress_callback = progress_callback
        self.stop_requested = False

        self.created_stores: Dict[str, Any] = {}
        self.folder_cache: Dict[Tuple[str, str], Any] = {}
        self.processed_count = 0
        
        # PST 파일 이름의 파트(chunk) 번호 추적
        self.pst_part_index: Dict[str, int] = {}
        
        # 로그 도배 방지용 (이미 출력한 대상 경로 저장)
        self.logged_targets = set()

    def request_stop(self):
        self.stop_requested = True

    def log_msg(self, msg: str):
        if self.progress_callback:
            self.progress_callback(msg)
        else:
            print(msg)

    def find_source_root(self):
        source_pst_path = (self.config.get("source_pst_path") or "").strip()
        source_store_name = (self.config.get("source_store_name") or "").strip()

        if source_pst_path:
            source_path = str(Path(source_pst_path).resolve())
            for store in self.ns.Stores:
                try:
                    if str(store.FilePath).lower() == source_path.lower():
                        return store.GetRootFolder()
                except Exception:
                    pass

            self.log_msg(f"[INFO] 원본 PST를 추가합니다: {source_path}")
            self.ns.AddStoreEx(source_path, OL_STORE_UNICODE)

            for store in self.ns.Stores:
                try:
                    if str(store.FilePath).lower() == source_path.lower():
                        return store.GetRootFolder()
                except Exception:
                    pass
            raise RuntimeError(f"Store를 찾지 못했습니다: {source_path}")

        if source_store_name:
            for store in self.ns.Stores:
                root = store.GetRootFolder()
                if root.Name == source_store_name:
                    return root
            available = [store.GetRootFolder().Name for store in self.ns.Stores]
            raise RuntimeError(f"'{source_store_name}'을 찾지 못했습니다. 목록: {available}")

        raise ValueError("source_store_name 또는 source_pst_path를 설정해야 합니다.")

    def get_periods(self) -> List[Period]:
        mode = self.config.get("split_mode", "year").lower()
        periods = []
        if mode == "custom":
            for p in self.config.get("custom_periods", []):
                start = datetime.fromisoformat(p["start"])
                end = datetime.fromisoformat(p["end"])
                periods.append(Period(p["name"], start, end))
        elif mode == "year":
            start_year = int(self.config.get("start_year", 2010))
            end_year = int(self.config.get("end_year", datetime.now().year + 1))
            for y in range(start_year, end_year + 1):
                periods.append(Period(str(y), datetime(y, 1, 1), datetime(y + 1, 1, 1)))
        elif mode == "half_year":
            start_year = int(self.config.get("start_year", 2010))
            end_year = int(self.config.get("end_year", datetime.now().year))
            for y in range(start_year, end_year + 1):
                periods.append(Period(f"{y}_1H", datetime(y, 1, 1), datetime(y, 7, 1)))
                periods.append(Period(f"{y}_2H", datetime(y, 7, 1), datetime(y + 1, 1, 1)))
        elif mode == "month":
            start_year = int(self.config.get("start_year", 2010))
            end_year = int(self.config.get("end_year", datetime.now().year))
            for y in range(start_year, end_year + 1):
                for m in range(1, 13):
                    next_m = m + 1
                    next_y = y
                    if next_m > 12:
                        next_m = 1
                        next_y += 1
                    periods.append(Period(f"{y:04d}-{m:02d}", datetime(y, m, 1), datetime(next_y, next_m, 1)))
        return periods

    def safe_filename(self, name: str) -> str:
        cleaned = re.sub(r'[\\/:*?"<>|]+', "_", name).strip()
        return cleaned or "Unknown"

    def get_target_pst_path(self, period_name: str, part_index: int) -> str:
        suffix = f"_part{part_index}" if part_index > 1 else ""
        pst_path = self.output_dir / f"Archive_{self.safe_filename(period_name)}{suffix}.pst"
        return str(pst_path.resolve())

    def get_or_create_target_root(self, period_name: str):
        # 파트 인덱스가 없으면 1로 초기화
        if period_name not in self.pst_part_index:
            self.pst_part_index[period_name] = 1

        part_index = self.pst_part_index[period_name]
        pst_path_str = self.get_target_pst_path(period_name, part_index)
        
        # 파일 크기 확인: 설정된 용량 이상이면 파트 증가
        if os.path.exists(pst_path_str):
            size = os.path.getsize(pst_path_str)
            if size >= self.max_pst_size_bytes:
                self.log_msg(f"[INFO] {pst_path_str} 용량이 설정값({size / (1024**3):.1f}GB)을 초과했습니다. 새로운 파트를 생성합니다.")
                # MAPI에서 기존 Store 분리 시도 (단순 분리가 안 될 수 있으므로 이름으로 관리)
                # 안전하게 새로운 파트 인덱스로 이동
                self.pst_part_index[period_name] += 1
                part_index = self.pst_part_index[period_name]
                pst_path_str = self.get_target_pst_path(period_name, part_index)
                
                # 기존 캐시 초기화
                keys_to_remove = [k for k in self.folder_cache if k[0] == period_name]
                for k in keys_to_remove:
                    del self.folder_cache[k]
                if period_name in self.created_stores:
                    del self.created_stores[period_name]

        if period_name in self.created_stores:
            return self.created_stores[period_name], pst_path_str

        # 이미 열려 있는지 확인
        for store in self.ns.Stores:
            try:
                if str(store.FilePath).lower() == pst_path_str.lower():
                    root = store.GetRootFolder()
                    self.created_stores[period_name] = root
                    return root, pst_path_str
            except Exception:
                pass

        if self.dry_run:
            self.created_stores[period_name] = None
            return None, pst_path_str

        self.ns.AddStoreEx(pst_path_str, OL_STORE_UNICODE)

        for store in self.ns.Stores:
            try:
                if str(store.FilePath).lower() == pst_path_str.lower():
                    root = store.GetRootFolder()
                    try:
                        root.Name = f"Archive_{period_name}_p{part_index}"
                    except Exception:
                        pass
                    self.created_stores[period_name] = root
                    return root, pst_path_str
            except Exception:
                pass

        raise RuntimeError(f"대상 PST 생성 후 Store를 찾지 못했습니다: {pst_path_str}")

    def ensure_folder_path(self, target_root: Any, relative_parts: List[str], period_name: str):
        path_key = "/".join(relative_parts)
        cache_key = (period_name, path_key)
        if cache_key in self.folder_cache:
            return self.folder_cache[cache_key]

        if self.dry_run:
            self.folder_cache[cache_key] = None
            return None

        folder = target_root
        for part in relative_parts:
            found = None
            for sub in folder.Folders:
                if sub.Name == part:
                    found = sub
                    break
            if found is None:
                found = folder.Folders.Add(part)
            folder = found

        self.folder_cache[cache_key] = folder
        return folder

    def traverse_and_process(self, folder: Any, relative_parts: Optional[List[str]] = None, periods: List[Period] = None):
        if relative_parts is None:
            relative_parts = []
            
        if folder.Name.lower() in self.exclude_folders:
            self.log_msg(f"[SKIP] 제외된 폴더: {'/'.join(relative_parts + [folder.Name])}")
            return

        current_path = "/".join(relative_parts) if relative_parts else "Root"
        self.db.update_session(self.session_id, current_path)

        try:
            items = folder.Items
            # 날짜순 정렬 보장
            items.Sort("[ReceivedTime]", False)
        except Exception as e:
            e_str = str(e)
            if "알 수 없는 속성" in e_str or "Unknown property" in e_str:
                self.log_msg(f"[SKIP] 메일 외 폴더 건너뜀 (속성 없음): {folder.Name}")
            else:
                self.log_msg(f"[ERROR] 폴더 처리 중 예외 발생: {folder.Name} ({e})")
            return

        date_field_query = "[ReceivedTime]"
        if self.date_field == "sent":
            date_field_query = "[SentOn]"
        elif self.date_field == "created":
            date_field_query = "[CreationTime]"

        for period in periods:
            if self.stop_requested:
                self.log_msg("[INFO] 사용자에 의해 작업이 중단되었습니다.")
                return
            if self.max_items_per_run and self.processed_count >= self.max_items_per_run:
                return

            # Restrict 쿼리: 예) "[ReceivedTime] >= '01/01/2023 00:00 AM' AND [ReceivedTime] < '01/01/2024 00:00 AM'"
            start_str = period.start.strftime("%m/%d/%Y %I:%M %p")
            end_str = period.end.strftime("%m/%d/%Y %I:%M %p")
            query = f"{date_field_query} >= '{start_str}' AND {date_field_query} < '{end_str}'"
            
            try:
                restricted_items = items.Restrict(query)
                count = restricted_items.Count
            except Exception as exc:
                self.log_msg(f"[WARNING] Restrict 실패 ({query}): {exc}")
                continue
                
            if count == 0:
                continue
                
            # 뒤에서부터 접근 (이동시 컬렉션 변동 방지)
            # win32com에서 Count가 0보다 클 경우 1-based index
            idx = count
            while idx > 0:
                if self.stop_requested:
                    self.log_msg("[INFO] 사용자에 의해 작업이 중단되었습니다.")
                    return
                if self.max_items_per_run and self.processed_count >= self.max_items_per_run:
                    break
                try:
                    item = restricted_items.Item(idx)
                    self.process_item(item, relative_parts, period)
                except Exception as exc:
                    self.log_msg(f"[ERROR] 아이템 처리 오류 ({idx}): {exc}")
                finally:
                    idx -= 1

        for child in folder.Folders:
            if self.stop_requested:
                break
            self.traverse_and_process(child, relative_parts + [child.Name], periods)

    def process_item(self, item: Any, relative_parts: List[str], period: Period, is_retry: bool = False):
        try:
            item_class = getattr(item, "Class", None)
            if item_class != OL_MAIL_ITEM_CLASS and not self.include_non_mail_items:
                return

            entry_id = getattr(item, "EntryID", "NO_ID")
            subject = str(getattr(item, "Subject", ""))[:200]
            
            # 날짜 가져오기 (해시용)
            dt_obj = None
            if self.date_field == "sent":
                dt_obj = item.SentOn
            elif self.date_field == "created":
                dt_obj = item.CreationTime
            else:
                dt_obj = item.ReceivedTime
                
            received_time_str = dt_obj.isoformat() if hasattr(dt_obj, 'isoformat') else str(dt_obj)

            if self.db.is_processed(entry_id, subject, received_time_str):
                # 이미 처리됨 (재시작 시 스킵)
                return

            att_count = 0
            att_size_mb = 0.0
            try:
                if item.Attachments:
                    att_count = item.Attachments.Count
                    for i in range(1, att_count + 1):
                        att_size_mb += getattr(item.Attachments.Item(i), "Size", 0) / (1024 * 1024)
            except Exception:
                pass

            target_root, target_pst_path = self.get_or_create_target_root(period.name)
            target_folder = self.ensure_folder_path(target_root, relative_parts, period.name)
            
            folder_path_str = "/".join(relative_parts) if relative_parts else "Root"
            target_key = f"{os.path.basename(target_pst_path)} 내부의 [{folder_path_str}] 폴더"
            
            if target_key not in self.logged_targets:
                self.log_msg(f"[{'DRY_RUN' if self.dry_run else self.action.upper()}] 진행 타겟 위치: {target_key}")
                self.logged_targets.add(target_key)

            if self.dry_run:
                self.log_msg(f"[DRY_RUN] {period.name} | {subject} -> {os.path.basename(target_pst_path)}")
            else:
                if self.action == "move":
                    item.Move(target_folder)
                elif self.action == "copy":
                    copied = item.Copy()
                    copied.Move(target_folder)
                else:
                    self.log_msg(f"[ERROR] 알 수 없는 action: {self.action}")
            
            self.db.record_item(entry_id, subject, received_time_str, os.path.basename(target_pst_path), "/".join(relative_parts), att_count, att_size_mb)
            
            self.processed_count += 1
            if self.processed_count % 50 == 0:
                self.log_msg(f"[PROGRESS] {self.processed_count}건 처리 완료...")

        except Exception as e:
            e_str = str(e)
            # Outlook 용량 제한 도달 에러 (0x8004060C / -2147219956)
            if ("-2147219956" in e_str or "최대치" in e_str) and not is_retry:
                self.log_msg(f"[WARNING] PST 용량 한계 도달 에러 감지됨! 강제로 다음 파일로 분할합니다.")
                # 강제 분할을 위해 인덱스 증가 및 캐시 삭제
                self.pst_part_index[period.name] = self.pst_part_index.get(period.name, 1) + 1
                if period.name in self.created_stores:
                    del self.created_stores[period.name]
                self.folder_cache.clear()
                
                # 동일한 아이템으로 재시도
                return self.process_item(item, relative_parts, period, is_retry=True)
            else:
                self.log_msg(f"[ERROR] 아이템 처리 중 예외 발생: {e}")

    def run(self):
        source_root = self.find_source_root()
        root_name = source_root.Name
        periods = self.get_periods()
        
        self.log_msg(f"[START] 원본 Store: {root_name}")
        self.log_msg(f"[MODE] dry_run={self.dry_run}, action={self.action}, period_count={len(periods)}")
        
        self.traverse_and_process(source_root, [], periods)
        
        if self.stop_requested:
            self.db.update_session(self.session_id, "STOPPED", "STOPPED")
            self.log_msg(f"[DONE] 작업 중단됨. 처리 항목 수: {self.processed_count:,}")
        else:
            self.db.update_session(self.session_id, "COMPLETED", "COMPLETED")
            self.log_msg(f"[DONE] 처리 항목 수: {self.processed_count:,}")

def load_config(path: str):
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--config", default="config.json")
    args = parser.parse_args()

    try:
        config = load_config(args.config)
        engine = OutlookPstSplitterEngine(config)
        engine.run()
    except Exception as e:
        print(f"오류 발생: {e}")

if __name__ == "__main__":
    main()