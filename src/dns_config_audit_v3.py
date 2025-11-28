#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
DNS_Inspector 自動化組態稽核專案 - 稽核報告產生器

作者:
    (請填寫您的姓名)

相依套件 (Dependencies):
    - pandas
    - openpyxl
    - configparser (Python 內建)

執行前提 (Prerequisites):
    - 腳本執行目錄下必須存在一個正確配置的 `config.ini` 檔案。
    - `config.ini` 中指定的快照目錄下，必須存在至少兩份由 DNS_Snapshots.ps1 產生的快照檔案，方能進行比對。

版本歷程 (Version History):
    v2.1 (2025-08-28)
    - [功能新增] 新增稽核報告的郵件通知功能 (send_report_email)。
    - [功能優化] 通知郵件改為 HTML 格式，排版更精美，並在摘要中加入變更前後的總筆數統計。
    - [設定檔] `config.ini` 新增 [ReportEmail] 區塊，用於獨立管理報告通知的相關設定。

    v2.0 (2025-07-20)
    - 初始版本建立。
    - 完成核心功能：比對 CSV 快照並產生 Excel 稽核報告。
    - 建立完整的日誌記錄、錯誤處理與舊檔案清理機制。
        主要功能如下：
        1. 讀取由 PowerShell 腳本 (DNS_Snapshots.ps1) 所產生的 DNS 組態快照 (.csv)。
        2. 自動比對最新的兩份快照，識別出 DNS 紀錄的「新增」與「刪除」。
        3. 若發現任何變更，則會產生一份格式精美的 Excel 稽核報告。
        4. 內建生命週期管理，會自動清理過舊的快照與報告檔案。
        5. 所有行為皆透過外部 `config.ini` 檔案進行設定，具備高度彈性。
"""

import os
import glob
import pandas as pd
from datetime import datetime, timedelta
import logging
import sys
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.application import MIMEApplication # 用於附加檔案
import traceback
import configparser

# 直接從 openpyxl 匯入我們需要的所有樣式和工具類別
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

# --- 全域變數 ---
# 腳本的執行路徑，用於尋找設定檔
# getattr(sys, 'frozen', False) 用於判斷程式是否被打包成 .exe
# 這確保無論是在開發模式(.py)還是上線模式(.exe)下，都能準確找到設定檔
BASE_PATH = os.path.dirname(os.path.realpath(sys.executable if getattr(sys, 'frozen', False) else __file__))
CONFIG_FILE_PATH = os.path.join(BASE_PATH, 'config.ini')

# --- 設定檔讀取 ---
def load_config():
    """從 config.ini 讀取所有設定"""
    if not os.path.exists(CONFIG_FILE_PATH):
        # 如果找不到設定檔，就拋出一個明確的錯誤
        raise FileNotFoundError(f"設定檔 'config.ini' 不存在於腳本目錄: {BASE_PATH}")
    
    config = configparser.ConfigParser()
    config.read(CONFIG_FILE_PATH, encoding='utf-8')
    
    # 將讀取到的設定整理成一個字典，方便後續使用
    settings = {
        "snapshot_directory": config.get('Paths', 'snapshot_directory'),
        "report_output_directory": config.get('Paths', 'report_output_directory'),
        "log_directory": config.get('Paths', 'log_directory'),
        "retention_policy": {
            "snapshots": config.getint('Policy', 'days_to_keep_snapshots'),
            "reports": config.getint('Policy', 'days_to_keep_reports'),
            "logs": config.getint('Policy', 'days_to_keep_logs'),
        },
        "cleanup_targets": {
            "snapshots": config.getboolean('Policy', 'cleanup_snapshots'),
            "reports": config.getboolean('Policy', 'cleanup_reports'),
            "logs": config.getboolean('Policy', 'cleanup_logs'),
        },
        "email_settings": {
            "enabled": config.getboolean('Email', 'enabled'),
            "smtp_server": config.get('Email', 'smtp_server'),
            "smtp_port": config.getint('Email', 'smtp_port'),
            "sender": config.get('Email', 'sender'),
            # 將逗號分隔的收件人字串，轉換成一個列表
            "receivers": [email.strip() for email in config.get('Email', 'receivers').split(',') if email.strip()],
        },
        "report_email_settings": {
            "enabled": config.getboolean('ReportEmail', 'enabled', fallback=False),
            "subject": config.get('ReportEmail', 'subject', fallback="DNS Audit Report"),
            "receivers": [email.strip() for email in config.get('ReportEmail', 'receivers', fallback='').split(',') if email.strip()],
            "attach_report": config.getboolean('ReportEmail', 'attach_report', fallback=True)
        },
        "file_patterns": {
            "cleanup_snapshot_zones": config.get('FilePatterns', 'cleanup_snapshot_zones_pattern'),
            "cleanup_snapshot_fw": config.get('FilePatterns', 'cleanup_snapshot_fw_pattern'),
            "cleanup_report": config.get('FilePatterns', 'cleanup_report_pattern'),
            "compare_zones_prefix": config.get('FilePatterns', 'compare_zones_prefix'),
            "compare_fw_prefix": config.get('FilePatterns', 'compare_fw_prefix'),
            "cleanup_log": config.get('FilePatterns', 'cleanup_log_pattern'),
            "cleanup_log_ps": config.get('FilePatterns', 'cleanup_log_ps_pattern'),
        }
    }
    return settings

# --- 日誌與郵件功能 ---
def setup_logging(log_dir):
    """設定日誌記錄器"""
    if not os.path.exists(log_dir):
        os.makedirs(log_dir)

    # 依據當天日期建立日誌檔名
    log_filename = f"dns_audit_{datetime.now():%Y-%m-%d}.log"
    log_path = os.path.join(log_dir, log_filename)

    logger = logging.getLogger()
    logger.setLevel(logging.INFO)
    if logger.hasHandlers():
        logger.handlers.clear()
    try:
        sys.stdout.reconfigure(encoding='utf-8')
        sys.stderr.reconfigure(encoding='utf-8')
    except (TypeError, AttributeError):
        print("Warning: Could not reconfigure stdout/stderr encoding.")
    file_handler = logging.FileHandler(log_path, mode='a', encoding='utf-8')
    console_handler = logging.StreamHandler(sys.stdout)
    formatter = logging.Formatter('%(asctime)s - %(levelname)s - %(message)s')
    file_handler.setFormatter(formatter)
    console_handler.setFormatter(formatter)
    logger.addHandler(file_handler)
    logger.addHandler(console_handler)

def send_error_email(error_details, email_config):
    """當發生嚴重錯誤時，寄送 Email 通知"""
    if not email_config.get("enabled"):
        return
    logging.info("偵測到嚴重錯誤，正在準備寄送通知郵件...")
    msg = MIMEMultipart()
    msg['From'] = email_config["sender"]
    msg['To'] = ", ".join(email_config["receivers"])
    msg['Subject'] = "[嚴重錯誤] DNS_Inspector 稽核腳本執行失敗！"
    body = """
    DNS_Inspector 稽核腳本在執行過程中發生嚴重錯誤。
    錯誤時間: {current_time}
    詳細錯誤資訊:
    --------------------------------------------------
    {error_details}
    --------------------------------------------------
    """.format(current_time=datetime.now().strftime('%Y-%m-%d %H:%M:%S'), error_details=error_details)
    msg.attach(MIMEText(body, 'plain', 'utf-8'))
    try:
        with smtplib.SMTP(email_config["smtp_server"], email_config["smtp_port"]) as server:
            server.send_message(msg)
            logging.info(f"錯誤通知郵件已成功寄送至: {msg['To']}")
    except Exception as e:
        logging.error(f"寄送錯誤通知郵件時失敗: {e}", exc_info=True)

def send_report_email(report_config, email_sender_config, summary, report_path):
    """當產生稽核報告時，寄送 Email 通知"""
    if not report_config.get("enabled"):
        logging.info("報告郵件通知功能未啟用，跳過寄送。")
        return
    
    if not report_config.get("receivers"):
        logging.warning("報告郵件收件人未設定，無法寄送。")
        return

    logging.info("偵測到組態變更，正在準備寄送稽核報告郵件...")
    
    msg = MIMEMultipart()
    msg['From'] = email_sender_config["sender"]
    msg['To'] = ", ".join(report_config["receivers"])
    msg['Subject'] = report_config["subject"]

    body = f"""
    <html>
    <head></head>
    <body style="font-family: 'Microsoft JhengHei', '微軟正黑體', sans-serif; font-size: 14px;">
        <p>您好,</p>
        <p>DNS_Inspector 已完成今日的自動化稽核作業，並發現組態發生變更。</p>
        
        <h3 style="color: #0056b3;">變更摘要</h3>
        <div>{summary}</div>
        
        <p>詳細的變更內容請參考附件中的 Excel 報告。</p>
        <hr style="border: none; border-top: 1px solid #cccccc;">
        <p style="font-size: 12px; color: #888888;">
            此為系統自動發送的通知郵件，請勿直接回覆。<br>
            稽核時間: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}
        </p>
    </body>
    </html>
    """

    msg.attach(MIMEText(body, 'html', 'utf-8'))

    # 根據設定決定是否附加報告檔案
    if report_config.get("attach_report") and report_path and os.path.exists(report_path):
        try:
            with open(report_path, "rb") as attachment:
                part = MIMEApplication(attachment.read(), Name=os.path.basename(report_path))
                part['Content-Disposition'] = f'attachment; filename="{os.path.basename(report_path)}"'
                msg.attach(part)
                logging.info(f"已成功附加報告檔案: {os.path.basename(report_path)}")
        except Exception as e:
            logging.error(f"附加報告檔案 {report_path} 時發生錯誤: {e}", exc_info=True)

    try:
        with smtplib.SMTP(email_sender_config["smtp_server"], email_sender_config["smtp_port"]) as server:
            server.send_message(msg)
            logging.info(f"稽核報告郵件已成功寄送至: {msg['To']}")
    except Exception as e:
        logging.error(f"寄送稽核報告郵件時失敗: {e}", exc_info=True)

def cleanup_old_files(retention_policy, targets, file_patterns, snapshot_dir, report_dir, log_dir):
    """清理舊檔案"""
    logging.info("--- 開始清理舊檔案 ---")
    def perform_cleanup(pattern, days_to_keep):
        if days_to_keep <= 0:
            return 0
        logging.info(f"正在檢查模式 '{pattern}' (保留最近 {days_to_keep} 天)...")
        cutoff_date = datetime.now() - timedelta(days=days_to_keep)
        count = 0
        for file_path in glob.glob(pattern):
            try:
                if datetime.fromtimestamp(os.path.getmtime(file_path)) < cutoff_date:
                    os.remove(file_path)
                    logging.info(f"[清理] 已刪除舊檔案: {os.path.basename(file_path)}")
                    count += 1
            except Exception as e:
                logging.error(f"刪除檔案 {file_path} 時發生錯誤: {e}")
        return count
    total_cleaned_count = 0
    if targets.get("snapshots"):
        days = retention_policy.get("snapshots", 30)
        total_cleaned_count += perform_cleanup(os.path.join(snapshot_dir, file_patterns['cleanup_snapshot_zones']), days)
        total_cleaned_count += perform_cleanup(os.path.join(snapshot_dir, file_patterns['cleanup_snapshot_fw']), days)
    if targets.get("reports"):
        days = retention_policy.get("reports", 365)
        total_cleaned_count += perform_cleanup(os.path.join(report_dir, file_patterns['cleanup_report']), days)
    if targets.get("logs"):
        days = retention_policy.get("logs", 90)
        # 清理 Python 腳本的日誌
        total_cleaned_count += perform_cleanup(os.path.join(log_dir, file_patterns['cleanup_log']), days)
        # 清理 PowerShell 腳本的日誌
        total_cleaned_count += perform_cleanup(os.path.join(log_dir, file_patterns['cleanup_log_ps']), days)
    if total_cleaned_count == 0:
        logging.info("沒有找到需要清理的舊檔案。")
    else:
        logging.info(f"清理完成，共刪除 {total_cleaned_count} 個舊檔案。")


# ----------------- 核心功能 -----------------
def find_latest_files(directory, prefix):
    """尋找最新的兩個檔案"""
    search_pattern = os.path.join(directory, f"{prefix}*.csv")
    files = glob.glob(search_pattern)
    if len(files) < 2:
        logging.warning(f"找不到足夠的 '{prefix}' 檔案進行比較 (需要至少 2 個，目前找到 {len(files)} 個)。")
        return None, None
    files.sort(key=os.path.getmtime, reverse=True)
    latest_file, previous_file = files[0], files[1]
    logging.info(f"找到 '{prefix}' 檔案: \n  - 新版: {os.path.basename(latest_file)}\n  - 舊版: {os.path.basename(previous_file)}")
    return latest_file, previous_file

def compare_snapshots(df_old, df_new, key_columns):
    """比較快照"""
    for col in key_columns:
        if col not in df_old.columns: 
            df_old[col] = ''
        if col not in df_new.columns: 
            df_new[col] = ''
        df_old[col] = df_old[col].astype(str).fillna('')
        df_new[col] = df_new[col].astype(str).fillna('')
    merged_df = pd.merge(df_old, df_new, on=key_columns, how='outer', suffixes=('_old', '_new'), indicator=True)
    deleted_mask = merged_df['_merge'] == 'left_only'
    deleted = pd.DataFrame()
    if deleted_mask.any():
        original_cols = [c for c in df_old.columns if c not in key_columns]
        cols_to_select = key_columns + [f"{c}_old" for c in original_cols]
        rename_map = {f"{c}_old": c for c in original_cols}
        deleted = merged_df.loc[deleted_mask, cols_to_select].rename(columns=rename_map)
    created_mask = merged_df['_merge'] == 'right_only'
    created = pd.DataFrame()
    if created_mask.any():
        original_cols = [c for c in df_new.columns if c not in key_columns]
        cols_to_select = key_columns + [f"{c}_new" for c in original_cols]
        rename_map = {f"{c}_new": c for c in original_cols}
        created = merged_df.loc[created_mask, cols_to_select].rename(columns=rename_map)
    return created, deleted

def main():
    """主執行函數"""
    config = None
    try:
        config = load_config()
        setup_logging(config['log_directory'])
        logging.info("================== 開始執行 DNS 組態稽核 (v3.0) ==================")
        
        cleanup_old_files(
            config['retention_policy'], 
            config['cleanup_targets'], 
            config['file_patterns'], 
            config['snapshot_directory'], 
            config['report_output_directory'],
            config['log_directory']
        )
        
        logging.info("--- 開始尋找比對檔案 ---")
        zones_new_file, zones_old_file = find_latest_files(config['snapshot_directory'], config['file_patterns']['compare_zones_prefix'])
        fw_new_file, fw_old_file = find_latest_files(config['snapshot_directory'], config['file_patterns']['compare_fw_prefix'])
        if not (zones_new_file and fw_new_file):
            logging.error("缺少必要的快照檔案，無法繼續執行。")
            return
            
        try:
            df_zones_old = pd.read_csv(zones_old_file)
            df_zones_new = pd.read_csv(zones_new_file)
            df_fw_old = pd.read_csv(fw_old_file) if fw_old_file and os.path.getsize(fw_old_file) > 0 else pd.DataFrame(columns=['ZoneName', 'ForwarderIP'])
            df_fw_new = pd.read_csv(fw_new_file) if fw_new_file and os.path.getsize(fw_new_file) > 0 else pd.DataFrame(columns=['ZoneName', 'ForwarderIP'])
        except Exception as e:
            raise IOError(f"讀取 CSV 檔案時發生問題: {e}")
            
        logging.info("--- 正在比對 [正向對應區域] ---")
        zones_created, zones_deleted = compare_snapshots(df_zones_old, df_zones_new, key_columns=['名稱 (Name)', '父系網域名稱 (Parent Domain)', '紀錄類型 (Type)', 'IP位址 (IPAddress)'])
        logging.info(f"找到 {len(zones_created)} 筆新增, {len(zones_deleted)} 筆刪除。")
        
        logging.info("--- 正在比對 [條件式轉寄站] ---")
        fw_created, fw_deleted = compare_snapshots(df_fw_old, df_fw_new, key_columns=['ZoneName', 'ForwarderIP'])
        logging.info(f"找到 {len(fw_created)} 筆新增, {len(fw_deleted)} 筆刪除。")

        if zones_created.empty and zones_deleted.empty and fw_created.empty and fw_deleted.empty:
            logging.info("✅ 本次稽核未發現任何組態變更，不產出稽核報告。")
            return

        report_output_dir = config['report_output_directory']
        if not os.path.exists(report_output_dir):
            logging.info(f"報告輸出目錄不存在，正在建立: {report_output_dir}")
            os.makedirs(report_output_dir)
            
        report_filename = os.path.join(report_output_dir, f"DNS_稽核報告_{datetime.now():%Y-%m-%d_%H%M%S}.xlsx")
        logging.info("--- 正在產生 Excel 報告 ---")
        
        with pd.ExcelWriter(report_filename, engine='openpyxl') as writer:
            # --- 樣式定義 (【修正】: 改為多行定義) ---
            title_font = Font(size=20, bold=True, name='微軟正黑體')
            subtitle_font = Font(size=11, name='微軟正黑體')
            header_font = Font(bold=True, color="FFFFFF", name='微軟正黑體')
            header_fill = PatternFill(start_color="4F81BD", end_color="4F81BD", fill_type="solid")
            center_align = Alignment(horizontal='center', vertical='center')
            main_section_font = Font(size=16, bold=True, name='微軟正黑體', underline='single')
            sub_section_font = Font(size=14, bold=True, name='微軟正黑體')
            stats_header_font = Font(size=12, bold=True, name='微軟正黑體')

            sheet_name = "DNS 組態變更報告"
            if 'Sheet' in writer.book.sheetnames: 
                writer.book.remove(writer.book['Sheet'])
            worksheet = writer.book.create_sheet(title=sheet_name, index=0)
            
            # --- 寫入標頭 ---
            current_row = 1
            headers_info = [
                ("DNS 組態管理稽核報告", title_font),
                (f"檢核時間: {datetime.now():%Y-%m-%d %H:%M:%S}", subtitle_font),
                (f"比對版本(新) - 正向對應區域: {os.path.basename(zones_new_file)}", subtitle_font),
                (f"比對版本(舊) - 正向對應區域: {os.path.basename(zones_old_file)}", subtitle_font),
                (f"比對版本(新) - 條件式轉寄站: {os.path.basename(fw_new_file)}", subtitle_font),
                (f"比對版本(舊) - 條件式轉寄站: {os.path.basename(fw_old_file)}", subtitle_font)
            ]
            for text, font_style in headers_info:
                worksheet.merge_cells(f'A{current_row}:H{current_row}')
                cell = worksheet[f'A{current_row}']
                cell.value = text
                cell.font = font_style
                cell.alignment = center_align
                current_row +=1
            
            current_row += 1

            # --- 寫入統計區塊 ---
            worksheet.cell(row=current_row, column=1, value="■ 本次快照統計").font = main_section_font
            current_row += 1
            stats_data = {'項目': ['正向對應區域 總筆數:', '條件式轉寄站 總筆數:', '全部總筆數:'], '數量': [len(df_zones_new), len(df_fw_new), len(df_zones_new) + len(df_fw_new)]}
            df_stats = pd.DataFrame(stats_data)
            df_stats.to_excel(writer, sheet_name=sheet_name, startrow=current_row, index=False, header=False)
            for i in range(len(df_stats)):
                worksheet.cell(row=current_row + i + 1, column=1).font = stats_header_font
                worksheet.cell(row=current_row + i + 1, column=2).font = stats_header_font
            current_row += len(df_stats) + 3
            
            # --- 寫入變更報告區塊 ---
            def write_section(df, title):
                nonlocal current_row
                worksheet.cell(row=current_row, column=1, value=title).font = sub_section_font
                current_row += 1
                if not df.empty:
                    df_to_write = df.copy()
                    df_to_write.to_excel(writer, sheet_name=sheet_name, startrow=current_row, index=False)
                    for col_idx, value in enumerate(df_to_write.columns, 1):
                        cell = worksheet.cell(row=current_row + 1, column=col_idx)
                        cell.font = header_font
                        cell.fill = header_fill
                    current_row += len(df_to_write) + 2
                else:
                    worksheet.cell(row=current_row, column=1, value="  (無異動)")
                    current_row += 2
            
            worksheet.cell(row=current_row, column=1, value="■ 正向對應區域 變更").font = main_section_font
            current_row += 2
            write_section(zones_created, "🟢 新增 (CREATED)")
            write_section(zones_deleted, "🔴 刪除 (DELETED)")
            current_row += 1
            worksheet.cell(row=current_row, column=1, value="■ 條件式轉寄站 變更").font = main_section_font
            current_row += 2
            write_section(fw_created, "🟢 新增 (CREATED)")
            write_section(fw_deleted, "🔴 刪除 (DELETED)")
            
            # --- 自動調整欄寬 ---
            all_dfs = {"zones": [zones_created, zones_deleted], "fw": [fw_created, fw_deleted]}
            all_columns = {}
            for df_list in all_dfs.values():
                for df in df_list:
                    if not df.empty:
                        for col in df.columns:
                            max_len = df[col].astype(str).map(lambda x: sum(2 if '\u4e00' <= char <= '\u9fff' else 1 for char in x)).max()
                            header_len = sum(2 if '\u4e00' <= char <= '\u9fff' else 1 for char in col)
                            all_columns[col] = max(all_columns.get(col, 0), max_len, header_len)
            
            col_map = {}
            # 建立一個包含所有可能欄位的映射表
            if not df_zones_new.empty:
                col_map.update({col: i + 1 for i, col in enumerate(df_zones_new.columns)})
            if not df_fw_new.empty:
                col_map.update({col: i + 1 for i, col in enumerate(df_fw_new.columns)})

            for col_name, col_width in all_columns.items():
                if col_name in col_map:
                    col_idx = col_map[col_name]
                    worksheet.column_dimensions[get_column_letter(col_idx)].width = col_width + 4

        logging.info(f"報告已產生: {report_filename}")

        # 寄送報告通知郵件
        # 組合郵件摘要資訊並寄送報告
        zones_old_count = len(df_zones_old)
        zones_new_count = len(df_zones_new)
        fw_old_count = len(df_fw_old)
        fw_new_count = len(df_fw_new)

        summary_text = (
            f"<ul>"
            f"    <li><strong>正向對應區域:</strong>"
            f"        <ul>"
            f"            <li>變更: {len(zones_created)} 筆新增, {len(zones_deleted)} 筆刪除。</li>"
            f"            <li>總數: 從 {zones_old_count} 筆變為 {zones_new_count} 筆。</li>"
            f"        </ul>"
            f"    </li>"
            f"    <li><strong>條件式轉寄站:</strong>"
            f"        <ul>"
            f"            <li>變更: {len(fw_created)} 筆新增, {len(fw_deleted)} 筆刪除。</li>"
            f"            <li>總數: 從 {fw_old_count} 筆變為 {fw_new_count} 筆。</li>"
            f"        </ul>"
            f"    </li>"
            f"</ul>"
        )

        send_report_email(
            report_config=config['report_email_settings'],
            email_sender_config=config['email_settings'], # 共用寄件伺服器設定
            summary=summary_text,
            report_path=report_filename
        )

    except Exception as e:
        error_message = traceback.format_exc()
        # 在寄送郵件前，先確保日誌有記錄
        if not logging.getLogger().hasHandlers():
            print(f"CRITICAL: 執行主程式時發生未預期的錯誤！\n{error_message}")
        else:
            logging.critical(f"執行主程式時發生未預期的錯誤！\n{error_message}")
        try:
            # 如果 config 成功載入，就使用它，否則建立一個空的 email_config
            email_conf = config.get("email_settings", {}) if config else {}
            send_error_email(f"錯誤訊息: {e}\n完整堆疊追蹤:\n{error_message}", email_conf)
        except Exception as email_e:
            logging.error(f"嘗試讀取設定檔並寄送錯誤郵件時再次失敗: {email_e}")

    finally:
        if logging.getLogger().hasHandlers():
            logging.info("================== DNS 組態稽核執行完畢 ==================\n\n\n")

if __name__ == "__main__":
    main()
