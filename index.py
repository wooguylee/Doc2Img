"""
문서를 이미지로 변환하는 GUI 프로그램
- PDF, HWP 파일을 PNG 이미지로 변환
- HWP: 한글과컴퓨터 아래한글 COM 자동화 사용
"""

import os
import sys
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import threading
import time
import tempfile

# PDF 처리
import fitz  # PyMuPDF

# 한글 COM 자동화
try:
    import win32com.client
    import pythoncom
    HWP_AVAILABLE = True
except ImportError:
    HWP_AVAILABLE = False

from PIL import Image


class Doc2ImgConverter:
    """문서를 이미지로 변환하는 클래스"""
    
    def __init__(self, root):
        self.root = root
        self.root.title("문서 → 이미지 변환기")
        self.root.geometry("700x600")
        self.root.resizable(True, True)
        
        self.selected_folder = tk.StringVar()
        self.dpi_var = tk.IntVar(value=300)
        self.converted_files = []  # 변환된 파일 목록
        self.setup_ui()
        
    def setup_ui(self):
        """UI 구성"""
        # 메인 프레임
        main_frame = ttk.Frame(self.root, padding="10")
        main_frame.pack(fill=tk.BOTH, expand=True)
        
        # 폴더 선택 영역
        folder_frame = ttk.LabelFrame(main_frame, text="폴더 선택", padding="10")
        folder_frame.pack(fill=tk.X, pady=(0, 10))
        
        self.folder_entry = ttk.Entry(folder_frame, textvariable=self.selected_folder, width=50)
        self.folder_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))
        
        browse_btn = ttk.Button(folder_frame, text="찾아보기...", command=self.browse_folder)
        browse_btn.pack(side=tk.RIGHT)
        
        # 설정 영역
        settings_frame = ttk.LabelFrame(main_frame, text="설정", padding="10")
        settings_frame.pack(fill=tk.X, pady=(0, 10))
        
        ttk.Label(settings_frame, text="해상도(DPI):").pack(side=tk.LEFT)
        dpi_combo = ttk.Combobox(settings_frame, textvariable=self.dpi_var, values=[150, 200, 300, 400, 600], width=10)
        dpi_combo.pack(side=tk.LEFT, padx=(5, 0))
        
        # 파일 목록 영역
        list_frame = ttk.LabelFrame(main_frame, text="변환 대상 파일", padding="10")
        list_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 스크롤바와 리스트박스
        scrollbar = ttk.Scrollbar(list_frame)
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.file_listbox = tk.Listbox(list_frame, yscrollcommand=scrollbar.set, height=5)
        self.file_listbox.pack(fill=tk.BOTH, expand=True)
        scrollbar.config(command=self.file_listbox.yview)
        
        # 진행 상태 영역
        progress_frame = ttk.LabelFrame(main_frame, text="진행 상태", padding="10")
        progress_frame.pack(fill=tk.X, pady=(0, 10))
        
        # 진행률 바와 퍼센트 표시
        progress_inner = ttk.Frame(progress_frame)
        progress_inner.pack(fill=tk.X, pady=(0, 5))
        
        self.progress_var = tk.DoubleVar()
        self.progress_bar = ttk.Progressbar(progress_inner, variable=self.progress_var, maximum=100)
        self.progress_bar.pack(side=tk.LEFT, fill=tk.X, expand=True)
        
        self.progress_percent = ttk.Label(progress_inner, text="0%", width=6)
        self.progress_percent.pack(side=tk.RIGHT, padx=(5, 0))
        
        self.status_label = ttk.Label(progress_frame, text="대기 중...")
        self.status_label.pack(anchor=tk.W)
        
        # 로그 영역
        log_frame = ttk.LabelFrame(main_frame, text="변환 로그", padding="10")
        log_frame.pack(fill=tk.BOTH, expand=True, pady=(0, 10))
        
        log_scrollbar = ttk.Scrollbar(log_frame)
        log_scrollbar.pack(side=tk.RIGHT, fill=tk.Y)
        
        self.log_text = tk.Text(log_frame, height=8, yscrollcommand=log_scrollbar.set, state=tk.DISABLED)
        self.log_text.pack(fill=tk.BOTH, expand=True)
        log_scrollbar.config(command=self.log_text.yview)
        
        # 로그 태그 설정 (색상)
        self.log_text.tag_config("info", foreground="black")
        self.log_text.tag_config("success", foreground="green")
        self.log_text.tag_config("error", foreground="red")
        self.log_text.tag_config("warning", foreground="orange")
        
        # 버튼 영역
        btn_frame = ttk.Frame(main_frame)
        btn_frame.pack(fill=tk.X)
        
        self.open_folder_btn = ttk.Button(btn_frame, text="📁 폴더 열기", command=self.open_output_folder, state=tk.DISABLED)
        self.open_folder_btn.pack(side=tk.LEFT)
        
        self.convert_btn = ttk.Button(btn_frame, text="▶ 변환 시작", command=self.start_conversion)
        self.convert_btn.pack(side=tk.RIGHT, padx=(5, 0))
        
        refresh_btn = ttk.Button(btn_frame, text="🔄 새로고침", command=self.refresh_file_list)
        refresh_btn.pack(side=tk.RIGHT)
        
        # HWP 지원 상태 표시
        if HWP_AVAILABLE:
            hwp_status = ttk.Label(main_frame, text="✓ 한글(HWP) 변환 지원 (아래한글 COM 자동화)", foreground="green")
        else:
            hwp_status = ttk.Label(main_frame, text="✗ pywin32가 설치되지 않아 HWP 변환 불가", foreground="red")
        hwp_status.pack(anchor=tk.W)
    
    def browse_folder(self):
        """폴더 선택 대화상자"""
        folder = filedialog.askdirectory(title="변환할 문서가 있는 폴더를 선택하세요")
        if folder:
            self.selected_folder.set(folder)
            self.refresh_file_list()
    
    def refresh_file_list(self):
        """파일 목록 새로고침"""
        self.file_listbox.delete(0, tk.END)
        folder = self.selected_folder.get()
        
        if not folder or not os.path.isdir(folder):
            return
        
        files = self.get_document_files(folder)
        for file in files:
            self.file_listbox.insert(tk.END, file)
        
        self.status_label.config(text=f"총 {len(files)}개 파일 발견")
    
    def get_document_files(self, folder):
        """PDF, HWP 파일 목록 가져오기"""
        files = []
        for file in os.listdir(folder):
            if file.lower().endswith(('.pdf', '.hwp')):
                files.append(file)
        return sorted(files)
    
    def start_conversion(self):
        """변환 시작"""
        folder = self.selected_folder.get()
        
        if not folder or not os.path.isdir(folder):
            messagebox.showwarning("경고", "폴더를 먼저 선택해주세요.")
            return
        
        files = self.get_document_files(folder)
        if not files:
            messagebox.showwarning("경고", "변환할 문서 파일이 없습니다.")
            return
        
        # 초기화
        self.clear_log()
        self.converted_files = []
        self.progress_var.set(0)
        self.progress_percent.config(text="0%")
        self.open_folder_btn.config(state=tk.DISABLED)
        
        self.add_log(f"=== 변환 시작: {len(files)}개 파일 ===", "info")
        self.add_log(f"출력 폴더: {folder}", "info")
        self.add_log(f"해상도: {self.dpi_var.get()} DPI", "info")
        self.add_log("", "info")
        
        # 백그라운드 스레드에서 변환 실행
        self.convert_btn.config(state=tk.DISABLED)
        thread = threading.Thread(target=self.convert_documents, args=(folder, files))
        thread.daemon = True
        thread.start()
    
    def convert_documents(self, folder, files):
        """문서 변환 실행"""
        # COM 초기화 (스레드에서 필요)
        if HWP_AVAILABLE:
            pythoncom.CoInitialize()
        
        total_files = len(files)
        converted = 0
        errors = []
        dpi = self.dpi_var.get()
        
        for idx, filename in enumerate(files):
            filepath = os.path.join(folder, filename)
            base_name = os.path.splitext(filename)[0]
            
            self.update_status(f"변환 중: {filename} ({idx + 1}/{total_files})")
            self.add_log(f"[{idx + 1}/{total_files}] {filename} 변환 중...", "info")
            
            try:
                if filename.lower().endswith('.pdf'):
                    page_count = self.convert_pdf_to_png(filepath, folder, base_name, dpi)
                elif filename.lower().endswith('.hwp'):
                    page_count = self.convert_hwp_to_png(filepath, folder, base_name, dpi)
                
                converted += 1
                # 페이지 수에 따라 로그 메시지 다르게 표시
                if page_count == 1:
                    self.add_log(f"  ✓ 완료: {page_count}페이지 → {base_name}.png", "success")
                else:
                    self.add_log(f"  ✓ 완료: {page_count}페이지 → {base_name}1.png ~ {base_name}{page_count}.png", "success")
                
                # 변환된 파일 목록에 추가
                if page_count == 1:
                    self.converted_files.append(f"{base_name}.png")
                else:
                    for i in range(1, page_count + 1):
                        self.converted_files.append(f"{base_name}{i}.png")
                    
            except Exception as e:
                error_msg = str(e)
                errors.append(f"{filename}: {error_msg}")
                self.add_log(f"  ✗ 오류: {error_msg}", "error")
            
            progress = ((idx + 1) / total_files) * 100
            self.update_progress(progress)
        
        # COM 해제
        if HWP_AVAILABLE:
            pythoncom.CoUninitialize()
        
        # 완료 메시지
        self.root.after(0, lambda: self.conversion_complete(converted, errors))
    
    def convert_pdf_to_png(self, pdf_path, output_folder, base_name, dpi=300):
        """PDF를 PNG로 변환"""
        doc = fitz.open(pdf_path)
        page_count = len(doc)
        
        for page_num in range(page_count):
            page = doc.load_page(page_num)
            
            # 고해상도로 렌더링
            mat = fitz.Matrix(dpi/72, dpi/72)
            pix = page.get_pixmap(matrix=mat)
            
            # 페이지가 1개면 원본 파일명, 2개 이상이면 1자리 숫자 페이지 번호 붙임
            if page_count == 1:
                output_path = os.path.join(output_folder, f"{base_name}.png")
            else:
                output_path = os.path.join(output_folder, f"{base_name}{page_num + 1}.png")
            pix.save(output_path)
            
            # 페이지별 진행 상황 로그
            self.add_log(f"    페이지 {page_num + 1}/{page_count} 저장됨", "info")
        
        doc.close()
        return page_count
    
    def convert_hwp_to_png(self, hwp_path, output_folder, base_name, dpi=300):
        """한글 COM 자동화를 사용하여 HWP를 PNG로 변환"""
        if not HWP_AVAILABLE:
            raise Exception("pywin32가 설치되지 않아 HWP 변환을 할 수 없습니다.")
        
        hwp = None
        pdf_path = None
        
        try:
            # 한글 COM 객체 생성
            hwp = win32com.client.Dispatch("HWPFrame.HwpObject")
            
            # 보안 모듈 설정 (API 사용 허용)
            hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
            
            # 파일 열기
            hwp.Open(hwp_path, "HWP", "forceopen:true")
            
            # 임시 PDF 파일 생성
            with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tmp:
                pdf_path = tmp.name
            
            # PDF로 저장 (HAction 사용)
            hwp.HAction.GetDefault("FileSaveAsPdf", hwp.HParameterSet.HFileOpenSave.HSet)
            hwp.HParameterSet.HFileOpenSave.filename = pdf_path
            hwp.HParameterSet.HFileOpenSave.Format = "PDF"
            hwp.HAction.Execute("FileSaveAsPdf", hwp.HParameterSet.HFileOpenSave.HSet)
            
            # 문서 닫기
            hwp.Clear(1)  # 1: 변경사항 저장 안함
            
            time.sleep(0.3)  # 파일 저장 대기
            
            # PDF를 PNG로 변환
            if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                page_count = self.convert_pdf_to_png(pdf_path, output_folder, base_name, dpi)
                return page_count
            else:
                raise Exception("PDF 변환 실패")
                
        except Exception as e:
            # 첫 번째 방법 실패 시 대체 방법 시도
            if hwp:
                try:
                    hwp.Clear(1)
                except:
                    pass
            
            # 대체 방법 시도
            return self.convert_hwp_alternative(hwp_path, output_folder, base_name, dpi)
            
        finally:
            # 임시 파일 정리
            if pdf_path and os.path.exists(pdf_path):
                try:
                    os.remove(pdf_path)
                except:
                    pass
    
    def convert_hwp_alternative(self, hwp_path, output_folder, base_name, dpi=300):
        """대체 방법: 다른 방식의 한글 COM 호출"""
        hwp = None
        pdf_path = None
        
        try:
            # 한글 COM 객체 생성 (다른 방식)
            hwp = win32com.client.gencache.EnsureDispatch("HWPFrame.HwpObject")
            
            # 보안 모듈 등록
            try:
                hwp.RegisterModule("FilePathCheckDLL", "FilePathCheckerModule")
            except:
                pass
            
            # 파일 열기
            hwp.Open(hwp_path)
            
            # 임시 PDF 파일
            with tempfile.NamedTemporaryFile(suffix='.pdf', delete=False) as tmp:
                pdf_path = tmp.name
            
            # SaveAs로 PDF 저장 시도
            try:
                hwp.SaveAs(pdf_path, "PDF")
            except:
                # HAction 방식 재시도
                hwp.HAction.GetDefault("FileSaveAsPdf", hwp.HParameterSet.HFileOpenSave.HSet)
                hwp.HParameterSet.HFileOpenSave.filename = pdf_path
                hwp.HAction.Execute("FileSaveAsPdf", hwp.HParameterSet.HFileOpenSave.HSet)
            
            hwp.Clear(1)
            time.sleep(0.3)
            
            if os.path.exists(pdf_path) and os.path.getsize(pdf_path) > 0:
                page_count = self.convert_pdf_to_png(pdf_path, output_folder, base_name, dpi)
                return page_count
            else:
                raise Exception("HWP를 PDF로 변환하는데 실패했습니다.")
                
        except Exception as e:
            raise Exception(f"HWP 변환 실패: {str(e)}\n아래한글이 설치되어 있는지 확인해주세요.")
            
        finally:
            if hwp:
                try:
                    hwp.Quit()
                except:
                    pass
            if pdf_path and os.path.exists(pdf_path):
                try:
                    os.remove(pdf_path)
                except:
                    pass
    
    def update_status(self, message):
        """상태 메시지 업데이트"""
        self.root.after(0, lambda: self.status_label.config(text=message))
    
    def update_progress(self, value):
        """진행률 업데이트"""
        self.root.after(0, lambda: self.progress_var.set(value))
        self.root.after(0, lambda: self.progress_percent.config(text=f"{int(value)}%"))
    
    def add_log(self, message, tag="info"):
        """로그 메시지 추가"""
        def _add():
            self.log_text.config(state=tk.NORMAL)
            self.log_text.insert(tk.END, f"{message}\n", tag)
            self.log_text.see(tk.END)  # 스크롤을 맨 아래로
            self.log_text.config(state=tk.DISABLED)
        self.root.after(0, _add)
    
    def clear_log(self):
        """로그 초기화"""
        self.log_text.config(state=tk.NORMAL)
        self.log_text.delete(1.0, tk.END)
        self.log_text.config(state=tk.DISABLED)
    
    def open_output_folder(self):
        """출력 폴더 열기"""
        folder = self.selected_folder.get()
        if folder and os.path.isdir(folder):
            os.startfile(folder)
    
    def conversion_complete(self, converted, errors):
        """변환 완료 처리"""
        self.convert_btn.config(state=tk.NORMAL)
        self.progress_var.set(100)
        self.progress_percent.config(text="100%")
        
        # 로그에 완료 메시지 추가
        self.add_log("", "info")
        self.add_log(f"=== 변환 완료 ===", "info")
        self.add_log(f"성공: {converted}개 파일", "success")
        self.add_log(f"생성된 이미지: {len(self.converted_files)}개", "success")
        
        if errors:
            self.add_log(f"오류: {len(errors)}개 파일", "error")
            
            error_msg = "\n".join(errors[:5])
            if len(errors) > 5:
                error_msg += f"\n... 외 {len(errors) - 5}개"
            messagebox.showwarning(
                "변환 완료",
                f"변환 완료: {converted}개 성공, {len(errors)}개 오류\n\n오류 발생:\n{error_msg}"
            )
        else:
            messagebox.showinfo("변환 완료", f"{converted}개 파일이 성공적으로 변환되었습니다.\n총 {len(self.converted_files)}개 이미지 생성됨")
        
        self.status_label.config(text=f"완료: {converted}개 파일 → {len(self.converted_files)}개 이미지 생성")
        
        # 폴더 열기 버튼 활성화
        if converted > 0:
            self.open_folder_btn.config(state=tk.NORMAL)


def main():
    """메인 함수"""
    root = tk.Tk()
    
    # 스타일 설정
    style = ttk.Style()
    style.theme_use('clam')  # Windows에서 깔끔한 테마
    
    app = Doc2ImgConverter(root)
    root.mainloop()


if __name__ == "__main__":
    main()
