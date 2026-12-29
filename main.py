#!/usr/bin/env python3
"""
自動上傳txt和epub文件到 https://ebook.cdict.info/mobi/ 進行mobi轉換
優化版 - 簡化輸出,支援命令列參數
"""

import os
import sys
import time
import re
from pathlib import Path
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from webdriver_manager.chrome import ChromeDriverManager
from selenium.common.exceptions import TimeoutException, ElementClickInterceptedException


class EbookConverter:
    def __init__(self, source_folder, output_folder=None):
        """初始化轉換器"""
        self.source_folder = Path(source_folder)
        self.output_folder = Path(output_folder) if output_folder else self.source_folder / 'mobi_output'
        self.output_folder.mkdir(exist_ok=True)
        
        # 配置Chrome選項
        chrome_options = Options()
        chrome_options.add_experimental_option('prefs', {
            'download.default_directory': str(self.output_folder.absolute()),
            'download.prompt_for_download': False,
            'download.directory_upgrade': True,
            'safebrowsing.enabled': True
        })
        
        chrome_options.add_argument('--disable-popup-blocking')
        chrome_options.add_experimental_option('excludeSwitches', ['enable-automation'])
        chrome_options.add_experimental_option('useAutomationExtension', False)
        chrome_options.add_argument('--headless')  # 無頭模式
        
        self.driver = webdriver.Chrome(
            service=Service(ChromeDriverManager().install()),
            options=chrome_options
        )
        
        self.driver.maximize_window()
        
        # 等待時間設定
        self.wait_timeout = 120
        self.page_load_wait = 5
        self.conversion_wait = 600  # 10分鐘
        self.check_interval = 20    # 每20秒檢查一次
        
        self.wait = WebDriverWait(self.driver, self.wait_timeout)
    
    def close_ads(self):
        """靜默關閉廣告彈窗"""
        try:
            # 處理 JavaScript alert
            try:
                alert = self.driver.switch_to.alert
                alert.accept()
                time.sleep(0.3)
            except:
                pass
            
            # 關閉 HTML 彈窗
            close_selectors = [
                "button.close", "a.close", "div.close",
                "[class*='close']", "[class*='Close']",
                "[id*='close']", "[id*='Close']",
                "button[aria-label='Close']",
                ".modal-close", ".popup-close",
            ]
            
            for selector in close_selectors:
                try:
                    elements = self.driver.find_elements(By.CSS_SELECTOR, selector)
                    for element in elements:
                        if element.is_displayed():
                            element.click()
                            time.sleep(0.2)
                except:
                    pass
        except:
            pass
    
    def safe_click(self, element):
        """安全地點擊元素"""
        try:
            element.click()
            return True
        except ElementClickInterceptedException:
            try:
                self.driver.execute_script("arguments[0].click();", element)
                return True
            except:
                return False
    
    def preprocess_txt(self, file_path):
        """預處理TXT - 加入章節標籤"""
        if file_path.suffix.lower() != '.txt':
            return file_path, 0
        
        try:
            import chardet
            with open(file_path, 'rb') as f:
                raw_data = f.read()
                result = chardet.detect(raw_data)
                encoding = result['encoding'] or 'utf-8'
            
            with open(file_path, 'r', encoding=encoding, errors='ignore') as f:
                content = f.read()
            
            # 章節正則
            chapter_patterns = [
                r'^第[一二三四五六七八九十百千萬0-9]{1,5}[篇卷部章節品目回]\s*.{0,30}$',
                r'^Chapter\s+\d+.*$',
                r'^CHAPTER\s+\d+.*$',
                r'^[壹貳參肆伍陸柒捌玖拾]+、.{1,30}$',
            ]
            
            lines = content.split('\n')
            processed_lines = []
            chapter_count = 0
            
            for line in lines:
                line_stripped = line.strip()
                is_chapter = False
                
                for pattern in chapter_patterns:
                    if re.match(pattern, line_stripped, re.IGNORECASE):
                        is_chapter = True
                        chapter_count += 1
                        processed_lines.append(f"<chapter>{line_stripped}")
                        break
                
                if not is_chapter:
                    processed_lines.append(line)
            
            if chapter_count == 0:
                return file_path, 0
            
            # 創建臨時文件
            import tempfile
            temp_file = tempfile.NamedTemporaryFile(
                mode='w', 
                suffix='.txt', 
                delete=False, 
                encoding='utf-8',
                dir=self.output_folder
            )
            temp_file.write('\n'.join(processed_lines))
            temp_file.close()
            
            return Path(temp_file.name), chapter_count
            
        except:
            return file_path, 0
    
    def get_files_to_convert(self):
        """獲取所有需要轉換的文件"""
        files = []
        for ext in ['*.txt', '*.epub']:
            files.extend(self.source_folder.glob(ext))
        return sorted(files)
    
    def convert_file(self, file_path, file_index, total_files):
        """轉換單個文件 - 簡化輸出版"""
        start_time = time.time()
        
        # 檢查是否已存在
        expected_mobi = self.output_folder / f"{file_path.stem}.mobi"
        if expected_mobi.exists():
            file_size = expected_mobi.stat().st_size / 1024 / 1024
            print(f"[{file_index}/{total_files}] ⏭️  {file_path.name} - 已存在 ({file_size:.1f}MB)")
            return True
        
        # 預處理
        processed_file = file_path
        chapter_count = 0
        temp_file_to_delete = None
        
        if file_path.suffix.lower() == '.txt':
            processed_file, chapter_count = self.preprocess_txt(file_path)
            if processed_file != file_path:
                temp_file_to_delete = processed_file
        
        print(f"[{file_index}/{total_files}] 🔄 {file_path.name}", end="")
        if chapter_count > 0:
            print(f" ({chapter_count}章)", end="")
        print(" - 處理中...", flush=True)
        
        try:
            # 訪問網站
            self.driver.get('https://ebook.cdict.info/mobi/')
            time.sleep(self.page_load_wait)
            self.close_ads()
            
            # 選擇文件
            file_input = self.wait.until(
                EC.presence_of_element_located((By.ID, "txt_file"))
            )
            file_input.send_keys(str(processed_file.absolute()))
            time.sleep(2)
            self.close_ads()
            
            # 填寫書名
            try:
                title_input = self.driver.find_element(By.ID, "title")
                title_input.clear()
                title_input.send_keys(file_path.stem)
            except:
                pass
            
            time.sleep(1)
            self.close_ads()
            
            # 選擇強制繁體
            try:
                force_tw = self.driver.find_element(
                    By.CSS_SELECTOR, 
                    "input[type='radio'][name='country'][value='tw']"
                )
                if not force_tw.is_selected():
                    self.safe_click(force_tw)
                    time.sleep(0.5)
            except:
                pass
            
            # 選擇手動章節
            if chapter_count > 0:
                try:
                    manual_chapter = self.driver.find_element(
                        By.CSS_SELECTOR,
                        "input[type='radio'][name='contents'][value='0']"
                    )
                    if not manual_chapter.is_selected():
                        self.safe_click(manual_chapter)
                        time.sleep(0.5)
                except:
                    pass
            
            time.sleep(1)
            self.close_ads()
            
            # 點擊下一步
            next_button = self.wait.until(
                EC.element_to_be_clickable((By.ID, "nextbutton"))
            )
            self.safe_click(next_button)
            time.sleep(2)
            self.close_ads()
            
            # 點擊開始上傳
            submit_button = self.wait.until(
                EC.visibility_of_element_located((By.ID, "submit_button"))
            )
            time.sleep(1)
            self.safe_click(submit_button)
            
            # 等待轉換完成
            conversion_start = time.time()
            conversion_complete = False
            
            while time.time() - conversion_start < self.conversion_wait:
                self.close_ads()
                
                try:
                    zone5 = self.driver.find_element(By.ID, "zone5")
                    if "下載" in zone5.text:
                        conversion_complete = True
                        break
                except:
                    pass
                
                time.sleep(self.check_interval)
            
            if not conversion_complete:
                elapsed = time.time() - start_time
                print(f"\r[{file_index}/{total_files}] ❌ {file_path.name} - 轉換超時 ({elapsed/60:.1f}分)", flush=True)
                return False
            
            # 下載文件
            self.close_ads()
            download_button = self.driver.find_element(By.ID, "download_button")
            self.safe_click(download_button)
            
            # 等待下載完成
            existing_files = set(self.output_folder.glob("*.mobi"))
            download_start = time.time()
            download_complete = False
            
            while time.time() - download_start < 120:
                self.close_ads()
                time.sleep(self.check_interval)
                
                current_files = set(self.output_folder.glob("*.mobi"))
                new_files = current_files - existing_files
                
                if new_files:
                    new_file = list(new_files)[0]
                    file_size = new_file.stat().st_size / 1024 / 1024
                    elapsed = time.time() - start_time
                    print(f"\r[{file_index}/{total_files}] ✅ {file_path.name} → {new_file.name} ({file_size:.1f}MB, {elapsed:.0f}秒)", flush=True)
                    download_complete = True
                    break
            
            if not download_complete:
                elapsed = time.time() - start_time
                print(f"\r[{file_index}/{total_files}] ⚠️  {file_path.name} - 下載未檢測到 ({elapsed:.0f}秒)", flush=True)
            
            return download_complete
            
        except Exception as e:
            elapsed = time.time() - start_time
            print(f"\r[{file_index}/{total_files}] ❌ {file_path.name} - 錯誤: {str(e)[:50]} ({elapsed:.0f}秒)", flush=True)
            return False
        
        finally:
            # 清理臨時文件
            if temp_file_to_delete and temp_file_to_delete.exists():
                try:
                    temp_file_to_delete.unlink()
                except:
                    pass
    
    def convert_all(self):
        """批量轉換所有文件"""
        files = self.get_files_to_convert()
        
        if not files:
            print("❌ 沒有找到txt或epub文件")
            return
        
        print("=" * 70)
        print("📚 MOBI 轉換器")
        print("=" * 70)
        print(f"📁 輸入: {self.source_folder}")
        print(f"📁 輸出: {self.output_folder}")
        print(f"📊 檔案: {len(files)} 個")
        print(f"⚙️  功能: 自動章節標記 | 強制繁體 | 手動章節")
        print("=" * 70)
        print()
        
        success_count = 0
        skipped_count = 0
        failed_files = []
        start_time = time.time()
        
        for i, file_path in enumerate(files, 1):
            # 檢查是否已存在
            expected_mobi = self.output_folder / f"{file_path.stem}.mobi"
            if expected_mobi.exists():
                # 已存在,直接跳過
                if self.convert_file(file_path, i, len(files)):
                    skipped_count += 1
            else:
                # 正常轉換
                if self.convert_file(file_path, i, len(files)):
                    success_count += 1
                else:
                    failed_files.append(file_path.name)
            
            # 文件間間隔
            if i < len(files):
                time.sleep(2)
        
        total_elapsed = time.time() - start_time
        
        print()
        print("=" * 70)
        print("🎉 轉換完成!")
        print("=" * 70)
        print(f"✅ 成功轉換: {success_count}")
        print(f"⏭️  跳過(已存在): {skipped_count}")
        print(f"❌ 失敗: {len(failed_files)}")
        print(f"📊 總計: {len(files)}")
        
        if total_elapsed < 60:
            print(f"⏱️  總耗時: {total_elapsed:.0f} 秒")
        else:
            print(f"⏱️  總耗時: {total_elapsed/60:.1f} 分鐘")
        
        if failed_files:
            print(f"\n❌ 失敗的文件:")
            for fname in failed_files:
                print(f"   • {fname}")
        
        print(f"\n📁 輸出文件夾: {self.output_folder}")
        print("=" * 70)
    
    def close(self):
        """關閉瀏覽器"""
        if self.driver:
            self.driver.quit()


def main():
    # 沒有參數：打開圖形介面
    if len(sys.argv) == 1:
        from gui import run_gui
        run_gui()
        return
    # --interactive：原本的命令列互動模式
    if sys.argv[1:] == ['--interactive']:
        sys.argv = sys.argv[:1]

    # 解析命令列參數
    if len(sys.argv) == 1:
        # 沒有參數,使用互動模式
        print("=" * 70)
        print("📚 MOBI 轉換器 - 自動化批量轉換")
        print("=" * 70)
        print("\n✨ 功能:")
        print("  • 自動跳過已轉換的文件 (斷點續傳)")
        print("  • TXT 自動偵測章節並標記 (支援 >200章)")
        print("  • 自動選擇「強制繁體」+「手動章節」")
        print("  • 智能等待,自動處理廣告彈窗")
        print("=" * 70)
        
        source_folder = input("\n請輸入文件夾路徑: ").strip()
        
        if not source_folder or not os.path.exists(source_folder):
            print("❌ 錯誤: 文件夾不存在")
            return
        
        output_folder = input("輸出文件夾 (直接Enter使用預設): ").strip()
        output_folder = output_folder if output_folder else None
        
    elif len(sys.argv) == 2:
        # 1個參數: 輸入資料夾
        source_folder = sys.argv[1]
        output_folder = None
        
        if not os.path.exists(source_folder):
            print(f"❌ 錯誤: 文件夾不存在: {source_folder}")
            return
            
    elif len(sys.argv) == 3:
        # 2個參數: 輸入資料夾 + 輸出資料夾
        source_folder = sys.argv[1]
        output_folder = sys.argv[2]
        
        if not os.path.exists(source_folder):
            print(f"❌ 錯誤: 輸入文件夾不存在: {source_folder}")
            return
    else:
        # 參數過多
        print("📚 MOBI 轉換器\n")
        print("用法:")
        print(f"  {sys.argv[0]}                           # 圖形介面")
        print(f"  {sys.argv[0]} --interactive             # 命令列互動模式")
        print(f"  {sys.argv[0]} <輸入資料夾>               # 輸出到 <輸入資料夾>/mobi_output")
        print(f"  {sys.argv[0]} <輸入資料夾> <輸出資料夾>   # 指定輸出位置\n")
        print("範例:")
        print(f"  {sys.argv[0]} ~/books")
        print(f"  {sys.argv[0]} ~/books ~/converted")
        return
    
    converter = EbookConverter(source_folder, output_folder)
    
    try:
        converter.convert_all()
    except KeyboardInterrupt:
        print("\n\n⚠️  使用者中斷")
    finally:
        print("\n正在關閉瀏覽器...")
        converter.close()


if __name__ == '__main__':
    main()
