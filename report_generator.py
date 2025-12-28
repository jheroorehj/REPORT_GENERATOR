# 인원수랑 문제수, 제목명, 소제목명, 전화번호(디폴트) 입력 받으면
# 엑셀 파일(인원수 * 문제수)이 생성되어서
# 사용자가 각 문제의 최고점과 학생이름-문제당 점수를 입력하면
# 학생별로 pdf가 생성된다.

import os
import sys
import textwrap
import pandas as pd
import matplotlib.pyplot as plt
from PyQt5.QtWidgets import QLabel, QVBoxLayout, QPushButton, QApplication, QWidget, QTextEdit, QLineEdit, QMessageBox, QFileDialog, QHBoxLayout, QCheckBox
from PyQt5 import QtCore
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib.pagesizes import A4
from matplotlib import font_manager
from PIL import Image

class MainWindow(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("학생 성적표 생성기")
        self.output_dir = None  # 저장 폴더 경로 초기화
        self.file_base_dir = None   # 파일 디렉터리 저장 경로 초기화
        self.file_path = None   # 엑셀 파일 경로 초기화
        self.complete_excel_path = None # 완성된 엑셀 파일 경로 초기화
        self.png_path =None # 항목분석 이미지 경로 초기화
        self.resources_path = None  # 리소스 폴더 경로 초기화

        # 기본 설정 값
        self.num_students = 10  # 인원수 기본값 설정
        self.num_problems = 10  # 문제수 기본값 설정
        self.title = "학원명"  # 제목명 기본값 설정
        self.subtitle = "모의고사 분석자료"  # 소제목명 기본값 설정
        self.phone = "000-0000-0000"  # 전화번호 기본값 설정

        # 레이아웃 설정
        self.resize(700, 800)
        self.layout = QVBoxLayout()

        # resources 폴더 선택 버튼
        self.resourcesFolderButton = QPushButton('리소스 폴더 선택', self)
        self.resourcesFolderButton.clicked.connect(self.selected_resources_folder)
        self.layout.addWidget(self.resourcesFolderButton)

        # 인원수 입력
        self.student_layout = QHBoxLayout()
        self.label_students = QLabel("인원수 :")
        self.entry_students = QLineEdit()
        self.entry_students.setText(str(self.num_students))  # 인원수 기본값 설정
        self.entry_students.textChanged.connect(self.update_fields)  # 입력 값 변경 시 변수 업데이트
        self.student_layout.addWidget(self.label_students)
        self.student_layout.addWidget(self.entry_students)
        self.layout.addLayout(self.student_layout)

        # 문제수 입력
        self.problem_layout = QHBoxLayout()
        self.label_problems = QLabel("문제수 :")
        self.entry_problems = QLineEdit()
        self.entry_problems.setText(str(self.num_problems))  # 문제수 기본값 설정
        self.entry_problems.textChanged.connect(self.update_fields)  # 입력 값 변경 시 변수 업데이트
        self.problem_layout.addWidget(self.label_problems)
        self.problem_layout.addWidget(self.entry_problems)
        self.layout.addLayout(self.problem_layout)

        # 제목명 입력
        self.title_layout = QHBoxLayout()
        self.label_title = QLabel("제목명 :")
        self.entry_title = QLineEdit()
        self.entry_title.setText(self.title)  # 제목명 기본값 설정
        self.entry_title.textChanged.connect(self.update_fields)  # 입력 값 변경 시 변수 업데이트
        self.title_layout.addWidget(self.label_title)
        self.title_layout.addWidget(self.entry_title)
        self.layout.addLayout(self.title_layout)

        # 소제목명 입력
        self.subtitle_layout = QHBoxLayout()
        self.label_subtitle = QLabel("소제목명 :")
        self.entry_subtitle = QLineEdit()
        self.entry_subtitle.setText(self.subtitle)  # 소제목명 기본값 설정
        self.entry_subtitle.textChanged.connect(self.update_fields)  # 입력 값 변경 시 변수 업데이트
        self.subtitle_layout.addWidget(self.label_subtitle)
        self.subtitle_layout.addWidget(self.entry_subtitle)
        self.layout.addLayout(self.subtitle_layout)

        # 전화번호 입력
        self.phone_layout = QHBoxLayout()
        self.label_phone = QLabel("전화번호 :")
        self.entry_phone = QLineEdit()
        self.entry_phone.setText(self.phone)  # 전화번호 기본값 설정
        self.entry_phone.textChanged.connect(self.update_fields)  # 입력 값 변경 시 변수 업데이트
        self.phone_layout.addWidget(self.label_phone)
        self.phone_layout.addWidget(self.entry_phone)
        self.layout.addLayout(self.phone_layout)

        # 저장용 폴더 생성 버튼
        self.createFolderButton = QPushButton('저장용 폴더 선택', self)
        self.createFolderButton.clicked.connect(self.save_to_selected_folder)
        self.layout.addWidget(self.createFolderButton)

        # 학생 정보 처리 버튼
        self.CalculateButton = QPushButton('학생 정보 처리', self)
        self.CalculateButton.clicked.connect(self.calculate_scores_and_rank)
        self.layout.addWidget(self.CalculateButton)

        # 응시 인원 포함 여부 체크박스
        self.checkbox_layout = QHBoxLayout()
        self.checkbox_layout.setAlignment(QtCore.Qt.AlignLeft)
        self.label_checkbox = QLabel("응시 인원 포함 여부 ")
        self.checkbox_include_participants = QCheckBox()
        self.include_participants = True
        self.checkbox_include_participants.setChecked(self.include_participants)  # 기본값 설정
        self.checkbox_include_participants.stateChanged.connect(self.update_checkbox_state)  # 체크 상태 변경 시 함수 호출
        self.checkbox_layout.addWidget(self.label_checkbox)
        self.checkbox_layout.addWidget(self.checkbox_include_participants)
        self.layout.addLayout(self.checkbox_layout)

        # pdf 생성 버튼
        self.CreatePDFButton = QPushButton('학생별 PDF 생성', self)
        self.CreatePDFButton.clicked.connect(self.create_pdf)
        self.layout.addWidget(self.CreatePDFButton)

        # 로그 박스
        self.logTextEdit = QTextEdit(self)
        self.logTextEdit.setReadOnly(True)
        self.layout.addWidget(self.logTextEdit)

        self.setLayout(self.layout)

    # 변수 업데이트
    def update_fields(self):
        try:self.num_students = int(self.entry_students.text())
        except ValueError:self.num_students = 0

        try:self.num_problems = int(self.entry_problems.text())
        except ValueError:self.num_problems = 0

        self.title = self.entry_title.text()
        self.subtitle = self.entry_subtitle.text()
        self.phone = self.entry_phone.text()

    # 응시인원 포함 여부
    def update_checkbox_state(self, state):
        self.include_participants = state == QtCore.Qt.Checked
        if self.include_participants: self.update_log("[알림] 응시 인원을 포함합니다.")
        else: self.update_log("[알림] 응시 인원을 포함하지 않습니다.")

    # 로그박스 업데이트
    def update_log(self, message):
        self.logTextEdit.append(message)
        QApplication.processEvents()
        
    # 셀 형식 지정
    def cell_type(self,cell,al=None,ft=None,fl=None,bd=None):
        if al and al == 1 : cell.alignment = Alignment(horizontal="justify", vertical="center")
        else: cell.alignment = Alignment(horizontal="center", vertical="center")

        if ft: 
            if ft == 1 : cell.font = Font(name="나눔고딕", size=12, bold=True, color="000000")
            elif ft == 2 : cell.font = Font(name="나눔고딕", size=12, bold=False, color="000000")

        if fl: 
            fill_colors = {1: "D2E0FB", 2: "FEF9D9", 3: "DEE5D4", 4: "8EACCD", 5: "D3D3D3"}
            if fl in fill_colors:  cell.fill = PatternFill(start_color=fill_colors[fl], end_color=fill_colors[fl], fill_type="solid")

        if bd and bd == 1 : cell.border = Border(
                left=Side(style="thick"), right=Side(style="thick"), 
                top=Side(style="thick"), bottom=Side(style="thick"))

    # 리소스 폴더 선택 후 경로 저장
    def selected_resources_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "리소스 폴더 선택")
        if folder:
            self.resources_path = folder
            self.update_log(f"[리소스 폴더] '{folder}' 선택\n")

            # 필수 리소스 파일 확인
            required_files = ["나눔고딕/NanumFontSetup_TTF_GOTHIC/NanumGothic.ttf",
                            "나눔고딕/NanumFontSetup_TTF_GOTHIC/NanumGothicBold.ttf",
                            "htv_boxplot.png"]
            missing_files = []
            for file in required_files:
                if not os.path.exists(os.path.join(folder, file)):
                    missing_files.append(file)

            if missing_files:
                self.update_log(f"[경고] 다음 필수 파일이 없습니다: {', '.join(missing_files)}\n")
            else:
                self.update_log("[확인] 모든 필수 리소스 파일이 존재합니다.\n")

    # 선택한 폴더에 엑셀 파일 저장
    def save_to_selected_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "저장용 폴더 선택")
        if folder:
            self.output_dir = folder  # 선택한 폴더 경로를 저장
            self.update_log(f"[폴더] '{folder}' 에")
            self.create_excel()  # 폴더가 선택되면 엑셀 파일 생성

    # 형식에 맞춘 엑샐 파일 생성
    def create_excel(self):
        try:
            num_students = int(self.entry_students.text())
            num_problems = int(self.entry_problems.text())
            main_title = self.entry_title.text()
            
            # 엑셀 파일 저장 경로 설정
            excel_path = os.path.join(self.output_dir, f"{main_title}.xlsx")
            wb = Workbook()
            ws = wb.active
            ws.title = "학생정보"
            
            # 헤더와 제목 설정
            self.setup_headers_and_title(ws, num_problems)

            # 학생 정보 행 생성
            self.populate_rows(ws, num_students, num_problems)

            # 엑셀 파일 저장
            wb.save(excel_path)
            self.update_log(f"    > [엑셀 파일] '{os.path.relpath(excel_path).replace('\\', '/')}' 이 생성되었습니다.\n")
            return excel_path

        except Exception as e:
            self.update_log(f"[오류] {e}\n")

    # 성적 처리 및 엑셀 업데이트
    def calculate_scores_and_rank(self):
        # 파일 경로와 기본 시트 불러오기
        self.file_path, _ = QFileDialog.getOpenFileName(self, "엑셀 파일 선택", "", "Excel Files (*.xlsx)")
        self.update_log(f"[엑셀 파일] '{os.path.relpath(self.file_path)}' 선택")

        df = pd.read_excel(self.file_path)
        num_students = int(self.entry_students.text())
        num_problems = int(self.entry_problems.text())
        main_title = self.entry_title.text()

        self.file_base_dir, _ = os.path.split(self.file_path)
        processing_excel_path = os.path.join(self.file_base_dir, f"{main_title}_문항분석입력.xlsx")

        # 실제 데이터의 학생 및 문제 수 확인
        actual_num_students = df.shape[0] - 1  # 2행부터 시작하므로 1을 뺌
        # 문제는 3열부터 시작 (처음 파일에는 점수, 석차 열이 없음)
        actual_num_problems = df.shape[1] - 2  # INDEX, 이름만 제외

        # 학생 및 문제 수 검증
        if actual_num_students != num_students or actual_num_problems != num_problems:
            error_message = (f"[오류] 엑셀 파일의 데이터가 입력된 학생 수 및 문제 수와 다릅니다. \n"
                            f"    > 입력된 학생 수: {num_students}, 파일 내 학생 수: {actual_num_students}\n"
                            f"    > 입력된 문제 수: {num_problems}, 파일 내 문제 수: {actual_num_problems}\n")
            self.update_log(error_message)
            return  # 검증 실패 시 함수 종료

        # 각 문제의 배당점수 (2행에서 가져옴, 문제 수만큼만)
        max_points = df.iloc[0, 2:2+num_problems].fillna(0).astype(float).values
        total_max_points = max_points.sum()
        conversion_factor = 100 / total_max_points  # 100점 만점 환산 계수

        # 학생별 점수 계산 및 유효성 검사
        student_scores = []
        error_found = False

        for i in range(1, num_students + 1):  # 첫 행은 배당점수, 2행부터 학생 데이터
            student_name = df.iloc[i, 1]
            scores = df.iloc[i, 2:2+num_problems].fillna(0).astype(float).values
            student_score = 0

            for j, (score, max_score) in enumerate(zip(scores, max_points)):
                if score < 0 or score > max_score:
                    error_message = f"[오류] {student_name} - 문제 {j + 1}번 점수가 잘못되었습니다.\n    > 입력 점수: {score}, 배당 점수: {max_score}\n"
                    self.update_log(error_message)
                    error_found = True
                student_score += score * conversion_factor

            student_scores.append(round(student_score, 2))

        # 오류가 있으면 계산 중단
        if error_found:
            self.update_log("[오류] 점수 계산 중 오류가 발생하여 계산이 중단되었습니다.\n")
            return

        # 점수와 석차 추가
        df['점수'] = [f"100({(total_max_points):.0f})"] + student_scores  # 첫 행에는 None, 이후 계산된 점수 삽입
        df['석차'] = [None] + pd.Series(student_scores).rank(ascending=False, method='min').astype(int).tolist()

        wb = Workbook()
        ws = wb.active
        ws.title = "학생정보"

        # 헤더와 제목 설정
        self.setup_headers_and_title(ws, num_problems)

        # 학생 정보 행 생성 (데이터프레임 기반)
        self.populate_rows(ws, num_students, num_problems, df)

        # 두 번째 시트 생성
        ws2 = wb.create_sheet(title="문항분석")

        # 두 번째 시트 ("문항", "정답률", "관련 내용", "문항 분석")
        self.setup_sheet2(ws, ws2, num_students, num_problems, df)

        # 시트3~ ('종합평가_학생이름') 생성
        student_names = [ws.cell(row=i, column=2).value for i in range(3, num_students + 3)]
        for student_name in student_names:
            ws_assessment = wb.create_sheet(title=f'종합평가_{student_name}')
            self.setup_sheet_evaluation(ws_assessment, student_name)

        # 엑셀 파일 저장
        wb.save(processing_excel_path)
        self.update_log("    > 점수 계산 및 석차 부여가 완료되었습니다.")
        self.update_log("        > sheet '문항분석'에 정보를 입력해주세요.")
        self.update_log("        > sheet '종합평가'에 정보를 입력해주세요.\n")
        self.create_boxplot()

    # 헤더와 제목을 설정하는 함수
    def setup_headers_and_title(self, ws, num_problems):
        # INDEX 제목 설정
        index_title_cell = ws.cell(row=2, column=1, value="INDEX")
        self.cell_type(index_title_cell, ft=2)

        # 학생 이름 셀 병합 및 제목 설정
        ws.merge_cells(start_row=1, start_column=2, end_row=2, end_column=2)
        title_cell = ws.cell(row=1, column=2, value="학생이름")
        self.cell_type(title_cell, ft=1, fl=1)

        # 병합된 셀에 테두리 설정
        ws.cell(row=1, column=2).border = Border(left=Side(style="thick"), right=Side(style="thick"), top=Side(style="thick"))
        ws.cell(row=2, column=2).border = Border(left=Side(style="thick"), right=Side(style="thick"), bottom=Side(style="thick"))

        # 문제 번호 (문제 1, 문제 2, ...) 설정
        for col in range(3, num_problems + 3):
            problem_cell = ws.cell(row=1, column=col, value=f"{(col - 2):02}번")
            self.cell_type(problem_cell, ft=1, fl=1, bd=1)

    # 학생 정보와 점수를 입력할 행을 생성하는 함수
    def populate_rows(self, ws, num_students, num_problems, df=None):
        for col in range(num_problems):
            max_point_value = "" if df is None else df.iloc[0, col+2]
            max_point_cell = ws.cell(row=2, column=col+3, value=max_point_value)
            self.cell_type(max_point_cell, ft=1, fl=4, bd=1)

        if df is not None:
            sum_score_title = "점수"
            sum_score_title_cell = ws.cell(row=1, column=num_problems+3, value=sum_score_title)
            self.cell_type(sum_score_title_cell, ft=1, fl=1, bd=1)

            sum_score_title_cell2 = ws.cell(row=2, column=num_problems+3, value=df[sum_score_title].iloc[0])
            self.cell_type(sum_score_title_cell2, ft=1, fl=4, bd=1)

            # 학생 이름 셀 병합 및 제목 설정
            ws.merge_cells(start_row=1, start_column=num_problems+4, end_row=2, end_column=num_problems+4)
            rank_title_cell = ws.cell(row=1, column=num_problems+4, value="석차")
            self.cell_type(rank_title_cell, ft=1, fl=1)

            # 병합된 셀에 테두리 설정
            ws.cell(row=1, column=num_problems+4).border = Border(left=Side(style="thick"), right=Side(style="thick"), top=Side(style="thick"))
            ws.cell(row=2, column=num_problems+4).border = Border(left=Side(style="thick"), right=Side(style="thick"), bottom=Side(style="thick"))

        for i in range(num_students):
            # 인덱스 번호 설정
            index_cell = ws.cell(row=i + 3, column=1, value=f"{(i + 1):02}")
            index_cell.alignment = Alignment(horizontal="right", vertical="center")
            self.cell_type(index_cell, ft=2)
            
            # 학생 이름 설정
            name = "" if df is None else df.iloc[i + 1, 1]
            name_cell = ws.cell(row=i + 3, column=2, value=name)
            self.cell_type(name_cell, ft=1, fl=(3 if i % 2 == 0 else 2), bd=1)
            
            # 문제별 점수 셀 생성
            for col in range(num_problems):
                value = "" if df is None else df.iloc[i + 1, col + 2]
                score_cell = ws.cell(row=i + 3, column=col + 3, value=value)
                self.cell_type(score_cell, ft=2, bd=1)

            if df is not None:
                sum_score = df[sum_score_title].iloc[i + 1]
                sum_score_cell = ws.cell(row=i + 3, column=num_problems+3, value=sum_score)
                self.cell_type(sum_score_cell, ft=1, fl=(3 if i % 2 == 0 else 2), bd=1)

                rank = df["석차"].iloc[i + 1]
                rank_cell = ws.cell(row=i + 3, column=num_problems+4, value=rank)
                self.cell_type(rank_cell, ft=1, fl=(3 if i % 2 == 0 else 2), bd=1)

    # 두 번째 시트 서식 설정 및 내용 생성 함수
    def setup_sheet2(self, ws, ws2, num_students, num_problems, df=None):
        ws2.append(["문항", "정답률", "관련 내용", "문항 분석"])
        for col in range(1,5): self.cell_type(ws2.cell(row=1, column=col), ft=1, fl=5, bd=1)

        # 각 문항별 평균값 저장
        average_scores = []
        for col in range(2, num_problems + 2):
            sum_score = 0
            for row in range(1, num_students + 1):
                problem_score = df.iloc[row, col] or 0  # None 값을 0으로 대체
                sum_score += problem_score
            average_scores.append(sum_score/num_students)
        
        correct_rates = [average_scores[col-2]/df.iloc[0,col]*100 for col in range(2, num_problems + 2)]

        for row in range(2,num_problems + 2):
            for col in range(1,5):
                if col==1:self.cell_type(ws2.cell(row=row, column=col, value=f"{(row - 1):02}번"), ft=1, bd=1)  # 문항 번호
                elif col==2:self.cell_type(ws2.cell(row=row, column=col, value=f"{round(correct_rates[row - 2],2)}%"), ft=1, bd=1)  # 문항별 정답률
                else:self.cell_type(ws2.cell(row=row, column=col),al=1, ft=1, bd=1) # 관련내용, 문항분석

        # 열 너비 조정
        for col in ws2.columns:
            max_length = 0
            col_letter = col[0].column_letter  # 열의 문자 이름 가져오기
            for cell in col:
                try:
                    if len(str(cell.value)) > max_length:max_length = len(str(cell.value))
                except:pass

            if col_letter == 'C' : adjusted_width = (max_length + 2) * 4 
            elif col_letter == 'D' : adjusted_width = (max_length + 2) * 8 
            else : adjusted_width = (max_length + 2) * 2
            ws2.column_dimensions[col_letter].width = adjusted_width

        # 행 높이 조정 (문항 수만큼만 변경)
        for row in range(1, num_problems + 2):
            if row == 1 : ws2.row_dimensions[row].height = 25  # 첫 번째 행 높이
            else : ws2.row_dimensions[row].height = 75  # 나머지 행 높이

    # 학생 종합 평가 입력 시트 생성 함수
    def setup_sheet_evaluation(self, ws_assessment, student_name, df=None):
        ws_assessment.append(["Page", f"종합 평가 ({student_name})"])
        for row in range(1, 4):
            for col in range(1, 3):
                if row == 1: self.cell_type(ws_assessment.cell(row=row, column=col), ft=1, fl=5, bd=1)
                else:
                    if col == 1: self.cell_type(ws_assessment.cell(row=row, column=col, value=f"{row+1}"), ft=1, bd=1)
                    elif col == 2:
                        cell_value = df.iloc[row-2, col-1] if df is not None else ""
                        # float나 int를 문자열로 변환
                        if isinstance(cell_value, (int, float)):
                            cell_value = str(cell_value) if not pd.isna(cell_value) else ""
                        self.cell_type(ws_assessment.cell(row=row, column=col, value=cell_value), al=1, ft=1, bd=1)
        # 열 너비 조정
        for col in ws_assessment.columns:
            col_letter = col[0].column_letter  # 열의 문자 이름 가져오기
            if col_letter == 'A' : adjusted_width = 10
            elif col_letter == 'B' : adjusted_width = 90
            ws_assessment.column_dimensions[col_letter].width = adjusted_width

        # 행 높이 조정
        ws_assessment.row_dimensions[1].height = 25
        ws_assessment.row_dimensions[2].height = 75
        ws_assessment.row_dimensions[3].height = 425

    # 학생별 박스플롯 그래프 생성
    def create_boxplot(self):
        if not self.resources_path:
            self.update_log("[오류] 리소스 폴더를 먼저 선택해주세요.\n")
            return

        # 저장용 폴더에 PNG 폴더 생성
        output_directory = os.path.join(self.output_dir, f"학생별성취도분석_{self.title}")
        if not os.path.exists(output_directory):os.makedirs(output_directory)
        self.update_log(f"[PNG 폴더] '{os.path.relpath(output_directory).replace('\\', '/')}' 에")

        font_path = os.path.join(self.resources_path, "나눔고딕/NanumFontSetup_TTF_GOTHIC/NanumGothic.ttf")
        if not os.path.exists(font_path):
            self.update_log(f"[오류] 폰트 파일을 찾을 수 없습니다: {font_path}\n")
            return
        fontprop = font_manager.FontProperties(fname=font_path)
        df = pd.read_excel(self.file_path)
        
        num_problems = int(self.entry_problems.text())

        students = df['학생이름'][1:]
        problems = df.columns[2:num_problems+2]  # 문제 열들 선택
        high_scores = df.iloc[0, 2:num_problems+2]
        normalized_scores = [(df[problem][1:] / high_scores[problem]) * 100 for problem in problems]

        # 각 학생의 점수를 정규화하여 그래프에 추가
        for student_index, student in enumerate(students, start=1):
            # 그래프 크기 설정
            plt.figure(figsize=(10, 6))

            # 박스플롯 생성 - 문제별 점수를 리스트로 묶어서 각 문제별로 박스플롯 그리기(레이블:문제번호)
            box = plt.boxplot(normalized_scores, labels=problems, patch_artist=True)
            for patch in box['boxes']:patch.set_facecolor('lightgray')
            for median in box['medians']:median.set_color('black')
            plt.yticks(range(0, 101, 20))  # 0부터 100까지 20 단위로 y축 표기
            plt.grid(axis='y', color='gray', linestyle='--', linewidth=0.5)  # y축에 얇은 그리드 선 추가

            # 학생별 점수 표기
            student_scores = df.iloc[student_index, 2:num_problems+2]
            normalized_student_scores = (student_scores / high_scores) * 100
            plt.scatter(range(1, len(problems) + 1), normalized_student_scores, marker='o', color='orange', edgecolors='black', linewidths=1.5, zorder=5)

            # 평균 점수 계산 및 표시
            mean_scores = [normalized_score.mean() for normalized_score in normalized_scores]
            plt.scatter(range(1, len(problems) + 1), mean_scores, color='black', marker='x', zorder=4)

            # IQR을 이용한 이상치 계산 및 표기
            for problem_index, problem in enumerate(problems):
                normalized_score = normalized_scores[problem_index]
                q1, q3 = normalized_score.quantile(0.25), normalized_score.quantile(0.75)
                lower_bound, upper_bound = (q1 - 1.5 * (q3 - q1)), (q3 + 1.5 * (q3 - q1))

                # 이상치 여부 확인 후 별표 표기
                for student_index,_ in enumerate(students, start=1):
                    student_score = normalized_scores[problem_index].iloc[student_index - 1]
                    if student_score < lower_bound or student_score > upper_bound:
                        plt.scatter(problem_index + 1, student_score, marker='o', color='lightgray', edgecolors='gray', linewidths=0.5, zorder=3)

            # 그래프를 이미지 파일로 저장
            plt.xticks(fontproperties=fontprop)
            plt.yticks(fontproperties=fontprop)
            boxplot_output_path = os.path.join(output_directory, f"{student}_성취도분석.png")
            plt.savefig(boxplot_output_path, format='png', dpi=300)
            plt.close()

            self.update_log(f"    > [PNG] '/{student}_성취도분석.png' 가 생성되었습니다.")

        self.update_log(f"\n[알림] 성취도분석그래프가 모두 저장되었습니다.\n")

    # 문항분석 이미지로 저장
    def create_sheet2PNG(self):
        if not self.resources_path:
            self.update_log("[오류] 리소스 폴더를 먼저 선택해주세요.\n")
            return

        # 한국어 글꼴 설정
        font_path = os.path.join(self.resources_path, "나눔고딕/NanumFontSetup_TTF_GOTHIC/NanumGothic.ttf")
        if not os.path.exists(font_path):
            self.update_log(f"[오류] 폰트 파일을 찾을 수 없습니다: {font_path}\n")
            return
        fontprop = font_manager.FontProperties(fname=font_path)

        b_font_path = os.path.join(self.resources_path, "나눔고딕/NanumFontSetup_TTF_GOTHIC/NanumGothicBold.ttf")
        if not os.path.exists(b_font_path):
            self.update_log(f"[오류] Bold 폰트 파일을 찾을 수 없습니다: {b_font_path}\n")
            return
        b_fontprop = font_manager.FontProperties(fname=b_font_path)

        # 엑셀 파일 불러오기
        df = pd.read_excel(self.complete_excel_path, sheet_name="문항분석")

        # 필요한 범위 선택 (0번째 행 제외)
        selected_df = df.iloc[0:12, 0:4]  # 1-11행, A-D 열 선택 (0부터 시작)

        # NaN과 float를 문자열로 변환하는 함수
        def safe_wrap(x, width):
            if pd.isna(x) or x is None:
                return ""
            if isinstance(x, (int, float)):
                x = str(x)
            return '\n'.join(textwrap.wrap(str(x), width=width))

        # 3번째 열의 내용에 자동 줄바꿈 적용
        selected_df.iloc[:, 3] = selected_df.iloc[:, 3].apply(lambda x: safe_wrap(x, 30))
        selected_df.iloc[:, 2] = selected_df.iloc[:, 2].apply(lambda x: safe_wrap(x, 20))

        # 이미지 생성
        fig, ax = plt.subplots(figsize=(int(1.414*8), 8))  # 크기를 키워 가독성을 높입니다.
        ax.axis('off')  # 축 숨김

        # 테이블 생성 및 스타일링
        cell_table = ax.table(cellText=selected_df.values,
                         colLabels=selected_df.columns,
                         cellLoc='center',
                         loc='center')
        
        cell_table.auto_set_font_size(False)

       # 셀 크기와 폰트 개별 설정
        for (i, j), cell in cell_table.get_celld().items():
            if i == 0:
                # 헤더 행 스타일링
                cell.get_text().set_fontproperties(b_fontprop)  # 한국어 폰트 적용
                cell.set_fontsize(20)  # 제목 행 글꼴 크기
                cell.set_facecolor('#D3D3D3')  # 제목 행 배경색 연한 회색 (Light Gray)
            else:
                # 데이터 행 스타일링
                cell.get_text().set_fontproperties(fontprop)  # 한국어 폰트 적용
                cell.set_fontsize(16)  # 데이터 셀 글꼴 크기

            # 열 폭 조정
            if j == 0:cell.set_width(0.1)  # 0번 열의 폭 조정
            elif j == 1:cell.set_width(0.15)  # 1번 열의 폭 조정
            elif j == 2:cell.set_width(0.3)  # 2번 열의 폭 조정
            elif j == 3:cell.set_width(0.7)  # 3번 열의 폭 조정

            # 셀 높이 조정
            if i > 0:cell.set_height(0.2)  # 데이터 셀의 높이 증가
            else:cell.set_height(0.07)

            # 3번 열(문항 분석)은 왼쪽 정렬
            if j == 3 and i > 0:
                cell.set_text_props(ha='left', fontproperties=fontprop)  # 왼쪽 정렬 및 폰트 설정
                cell.set_fontsize(16)  # 데이터 셀 글꼴 크기
                cell.PAD = 0.03  # 셀의 패딩 제거
        
        # 파일 경로 설정 - 저장용 폴더에 생성
        png_name = f"{self.title}_문항분석.png"
        output_directory = os.path.join(self.output_dir, f"학생별성취도분석_{self.title}")
        self.png_path = os.path.join(output_directory, png_name)

        # 이미지 파일로 저장
        plt.savefig(self.png_path, bbox_inches='tight', dpi=600)  # dpi를 높여 해상도를 개선합니다.
        self.update_log(f"[PNG] '.../{os.path.basename(output_directory)}/{os.path.basename(self.png_path)}' 생성 \n")
        plt.close()

    """
        pdf-1 : 
            전화번호, 학원 로고
            제목, 소제목
            학생이름

        pdf-2 :
            전화번호, 학원 로고
            제목, 소제목
            문항, 정답률, 관련내용, 문항 분석

        pdf-3 :
            전화번호, 학원 로고
            학생개인성적표, 학생이름
            응시인원, 최고점, 학생점수, 학생등수
            문제별 성취도 분석 - 박스플롯
            종합 평가
    """
    def create_pdf(self):
        try:
            if not self.resources_path:
                self.update_log("[오류] 리소스 폴더를 먼저 선택해주세요.\n")
                return

            # 파일 경로와 기본 시트 불러오기
            self.complete_excel_path, _ = QFileDialog.getOpenFileName(self, "엑셀 파일 선택", "", "Excel Files (*.xlsx)")
            if not self.complete_excel_path:self.update_log("[오류] 파일이 선택되지 않았습니다.");return
            self.update_log(f"[완성된 엑셀 파일] '{os.path.relpath(self.complete_excel_path).replace('\\', '/')}' 선택")

            # 저장용 폴더에 PNG 및 PDF 폴더 생성
            output_directory = os.path.join(self.output_dir, f"학생별성취도분석_{self.title}")

            self.create_sheet2PNG()

            # PDF 폴더명: PDF_제목명_소제목명
            pdf_folder_name = f"PDF_{self.title}_{self.subtitle}"
            output_directory2 = os.path.join(self.output_dir, pdf_folder_name)
            if not os.path.exists(output_directory2):os.makedirs(output_directory2)
            self.update_log(f"[PDF 폴더] '{os.path.relpath(output_directory2).replace('\\', '/')}' 에")

            num_students = int(self.entry_students.text())
            num_problems = int(self.entry_problems.text())

            df_list = []
            df_list.append(pd.read_excel(self.complete_excel_path, sheet_name="학생정보"))
            for i in range(1, num_students + 1):
                student_name = df_list[0].iloc[i, 1]
                df_list.append(pd.read_excel(self.complete_excel_path, sheet_name=f"종합평가_{student_name}"))
            
            wb = Workbook()
            ws = wb.active
            ws.title = "학생정보"

            # 헤더와 제목 설정
            self.setup_headers_and_title(ws, num_problems)

            # 학생 정보 행 생성 (데이터프레임 기반)
            self.populate_rows(ws, num_students, num_problems, df_list[0])

            student_scores = [ws.cell(row=row, column=(self.num_problems + 3)).value for row in range(3, self.num_students + 3)]
            student_ranks = [ws.cell(row=row, column=(self.num_problems + 4)).value for row in range(3, self.num_students + 3)]
            avg_score = sum(student_scores) / self.num_students
            max_score = max(student_scores)

            for index_student in range(3, self.num_students + 3):
                student_name = ws.cell(row=index_student, column=2).value

                # 시트3~ ('종합평가_학생이름') 생성
                ws_assessment = wb.create_sheet(title=f'종합평가_{student_name}')
                self.setup_sheet_evaluation(ws_assessment, student_name, df_list[index_student-2])

                # 폰트 설정 (나눔고딕)
                font_name = "나눔고딕"
                fort_path = os.path.join(self.resources_path, "나눔고딕/NanumFontSetup_TTF_GOTHIC/NanumGothic.ttf")
                pdfmetrics.registerFont(TTFont(font_name, fort_path))

                # PDF 파일명: 제목명_소제목명_학생명.pdf
                pdf_filename = f"{self.title}_{self.subtitle}_{student_name}.pdf"
                student_PDF_path = os.path.join(output_directory2, pdf_filename)

                pdf = canvas.Canvas(student_PDF_path, pagesize=A4)
                width, height = A4
                pdf.setFont(font_name, 12)

                # PDF 페이지 1 생성
                self.add_header(pdf, width, height, self.phone, font_name)

                # 제목
                pdf.setFont(font_name, 33)
                pdf_title_1 = ' '.join(self.title)
                text_width = pdf.stringWidth(pdf_title_1, font_name)
                x_position = (width - text_width) / 2
                pdf.drawString(x_position, height/2+180, pdf_title_1)

                # 소제목
                pdf.setFont(font_name, 15)
                pdf_subtitle_1 = self.subtitle
                text_width = pdf.stringWidth(pdf_subtitle_1, font_name)
                x_position = (width - text_width) / 2
                pdf.drawString(x_position, height/2+135, pdf_subtitle_1)

                # 학생이름
                pdf.setFont(font_name, 24)
                text_width = pdf.stringWidth(student_name, font_name)
                x_position = (width - text_width) / 2
                pdf.drawString(x_position, height/3-45, student_name)

                self.add_footer(pdf, width, height, 1, font_name)
                pdf.showPage()

                # PDF 페이지 2 생성
                self.add_header(pdf, width, height, self.phone, font_name)

                # 제목
                pdf.setFont(font_name, 18)
                pdf_title_2 = ' '.join(self.title)
                text_width = pdf.stringWidth(pdf_title_2, font_name)
                x_position = (width - text_width) / 2
                pdf.drawString(x_position, height-70, pdf_title_2)

                # 소제목
                pdf.setFont(font_name, 12)
                pdf_subtitle_2 = self.subtitle
                text_width = pdf.stringWidth(pdf_subtitle_2, font_name)
                x_position = (width - text_width) / 2
                pdf.drawString(x_position, height-90, pdf_subtitle_2)

                # 문항 분석 표
                with Image.open(self.png_path) as img:image_width1, image_height1 = img.size
                aspect_ratio1 = image_width1 / image_height1
                target_width1 = 500
                target_height1 = target_width1 / aspect_ratio1
                pdf.drawImage(self.png_path, (width-target_width1)/2, height-(105+target_height1), width=target_width1, height=target_height1)

                self.add_footer(pdf, width, height, 2, font_name)
                pdf.showPage()

                # PDF 페이지 3 생성
                self.add_header(pdf, width, height, self.phone, font_name)
                pdf3_position_x, pdf3_position_y = 0, 0

                # 제목
                pdf.setFont(font_name, 21)
                text1 = "학생 개인 성적표"
                text_width = pdf.stringWidth(text1, font_name)
                pdf3_position_x = (width - text_width) / 2
                pdf3_position_y = height-80
                pdf.drawString(pdf3_position_x, pdf3_position_y, text1)

                # 학생 정보
                pdf.setFont(font_name, 15)
                text2 = f"학생이름 : {student_name}"
                text_width = pdf.stringWidth(text2, font_name)
                pdf3_position_x = (width - text_width) / 2
                pdf3_position_y -= 20
                pdf.drawString(pdf3_position_x, pdf3_position_y, text2)

                # 응시 인원
                if self.include_participants: 
                    pdf.setFont(font_name, 11)
                    text3 = f"응시 인원 : {int(self.num_students)}명"
                    text_width = pdf.stringWidth(text3, font_name)
                    pdf3_position_x = 30
                    pdf3_position_y -= 20
                    pdf.drawString(pdf3_position_x, pdf3_position_y, text3)
                else : pdf3_position_y -= 15

                # 전체 평균, 최고점
                pdf.setFont(font_name, 11)
                text4 = f"전체 평균 : {avg_score:.1f}점\t  최고점 : {max_score:.1f}점"
                text_width = pdf.stringWidth(text4, font_name)
                pdf3_position_x = 30
                pdf3_position_y -= 20
                pdf.drawString(pdf3_position_x, pdf3_position_y, text4)

                # 학생 점수, 학생 등수
                pdf.setFont(font_name, 11)
                text5 = f"학생 점수 : {student_scores[index_student-3]:.1f}점\t  학생 등수 : {int(student_ranks[index_student-3])}등"
                text_width = pdf.stringWidth(text5, font_name)
                pdf3_position_y -= 20
                pdf.drawString(pdf3_position_x, pdf3_position_y, text5)

                # 학생별 박스플롯 그래프
                student_boxplot_path = os.path.join(output_directory, f"{student_name}_성취도분석.png")
                with Image.open(student_boxplot_path) as img:image_width2, image_height2 = img.size
                aspect_ratio2 = image_width2 / image_height2
                target_width2 = 630
                target_height2 = target_width2 / aspect_ratio2
                pdf3_position_x = (width-target_width2)/2
                pdf3_position_y -= 20+target_height2
                pdf.drawImage(student_boxplot_path, pdf3_position_x, pdf3_position_y, width=target_width2, height=target_height2)

                # 성취도 분석 제목
                pdf.setFont(font_name, 18)
                text6 = "문제별 성취도 분석"
                text_width = pdf.stringWidth(text6, font_name)
                pdf3_position_x = (width - text_width) / 2
                pdf3_position_y += target_height2 - 20
                pdf.drawString(pdf3_position_x, pdf3_position_y, text6)

                # 라인 넣기
                pdf.setStrokeColorRGB(0, 0, 0)  # 선 색상 설정 (검정색)
                pdf.setLineWidth(2)  # 선의 두께 설정 (2 포인트)
                pdf3_position_x = 20
                pdf3_position_y -= target_height2 -25 + 5
                pdf.line(pdf3_position_x, pdf3_position_y, width - pdf3_position_x, pdf3_position_y)  # 선 그리기 (시작점과 끝점 지정)

                # 참고
                pdf.setFont(font_name, 9)
                text7 = "<참고>"
                text_width = pdf.stringWidth(text7, font_name)
                text7_position_x = 100
                text7_position_y = pdf3_position_y - 15
                pdf.drawString(text7_position_x, text7_position_y, text7)

                # 박스플롯 보는 방법
                htv_boxplot_path = os.path.join(self.resources_path, "htv_boxplot.png")
                with Image.open(htv_boxplot_path) as img:image_width3, image_height3 = img.size
                aspect_ratio3 = image_width3 / image_height3
                target_width3 = 350
                target_height3 = target_width3 / aspect_ratio3
                pdf3_position_x = (width-target_width3 + 15)/2
                pdf3_position_y -= target_height3 + 10
                pdf.drawImage(htv_boxplot_path, pdf3_position_x, pdf3_position_y, width=target_width3, height=target_height3)

                # 종합 평가 제목
                pdf.setFont(font_name, 15)
                text8 = "종합 평가"
                text_width = pdf.stringWidth(text8, font_name)
                pdf3_position_x = 40
                pdf3_position_y -= 20
                pdf.drawString(pdf3_position_x, pdf3_position_y, text8)

                # 박스 위치 및 크기 설정
                box_width, box_height = 550, 110
                pdf3_position_x = (width-box_width)/2
                pdf3_position_y -= 20 + box_height - 5
                box_x, box_y = pdf3_position_x, pdf3_position_y
                font_name, font_size = font_name, 12

                def text_converter(text, max_width, font_name=font_name, font_size=font_size, lines = []):
                    if text:
                        # float나 int를 문자열로 변환
                        text = str(text)
                        current_line = ""
                        current_width = 0
                        for char in text:
                            char_width = pdf.stringWidth(char, font_name, font_size)
        
                            # 현재 줄에 추가할 수 있으면 추가
                            if current_width + char_width <= max_width:
                                current_line += char
                                current_width += char_width
                            else:
                                lines.append(current_line)  # 현재 줄을 저장
                                current_line = char  # 새로운 줄 시작
                                current_width = char_width  # 새 줄의 너비 초기화
    
                        # 마지막 줄 추가
                        if current_line: lines.append(current_line)
                        return "\n".join(lines)
                    else: return None

                # 셀 값 읽기 (None이나 NaN 처리)
                cell_value1 = ws_assessment.cell(row=2, column=2).value
                cell_value2 = ws_assessment.cell(row=3, column=2).value

                # None이나 NaN을 빈 문자열로 변환
                if cell_value1 is None or (isinstance(cell_value1, float) and pd.isna(cell_value1)):
                    cell_value1 = ""
                if cell_value2 is None or (isinstance(cell_value2, float) and pd.isna(cell_value2)):
                    cell_value2 = ""

                box_text1 = text_converter(cell_value1, box_width-15) if cell_value1 else None
                box_text2 = text_converter(cell_value2, box_width-15) if cell_value2 else None

                # 박스 그리기
                pdf.setStrokeColorRGB(0, 0, 0)  # 박스 테두리 색상 (검정)
                pdf.setFillColorRGB(1, 1, 1)  # 박스 채우기 색상 (흰색)
                pdf.rect(box_x, box_y, box_width, box_height, fill=1)  # fill=1은 박스를 채우겠다는 의미

                if box_text1:
                    # 박스 안에 텍스트 추가
                    pdf.setFont(font_name, font_size)
                    lines = box_text1.split("\n")
                    line_height = font_size + 10  # 각 줄의 높이 (글자 크기 + 약간의 여백)

                    total_text_height = line_height * len(lines)
                    text_y = box_y + (box_height / 2) + (total_text_height / 2) - font_size

                    pdf.setFillColorRGB(0, 0, 0)  # 텍스트 색상 (검정)
                    for line in lines:
                        text_x = box_x + 10  # 왼쪽 여백 10pt
                        pdf.drawString(text_x, text_y, str(line))  # 문자열로 변환
                        text_y -= line_height  # 다음 줄로 이동

                self.add_footer(pdf, width, height, 3, font_name)

                if box_text2:
                    pdf.showPage()

                    self.add_header(pdf, width, height, self.phone, font_name)

                    # 박스 위치 및 크기 설정
                    box_width, box_height = 550, height-200
                    box_x, box_y = (width-box_width)/2, height - 100 - box_height
                    font_name, font_size = font_name, 12

                    # 박스 그리기
                    pdf.setStrokeColorRGB(0, 0, 0)  # 박스 테두리 색상 (검정)
                    pdf.setFillColorRGB(1, 1, 1)  # 박스 채우기 색상 (흰색)
                    pdf.rect(box_x, box_y, box_width, box_height, fill=1)  # fill=1은 박스를 채우겠다는 의미

                    # 박스 안에 텍스트 추가
                    pdf.setFont(font_name, font_size)
                    lines = box_text2.split("\n")
                    line_height = font_size + 10  # 각 줄의 높이 (글자 크기 + 약간의 여백)

                    text_y = box_y + box_height - line_height - 10

                    pdf.setFillColorRGB(0, 0, 0)  # 텍스트 색상 (검정)
                    for line in lines:
                        text_x = box_x + 10  # 왼쪽 여백 10pt
                        pdf.drawString(text_x, text_y, str(line))  # 문자열로 변환
                        text_y -= line_height  # 다음 줄로 이동

                    self.add_footer(pdf, width, height, 4, font_name)

                pdf.save()
                self.update_log(f"    > [PDF] '/{pdf_filename}' 가 생성되었습니다.")

            self.update_log(f"\n[알림] 모든 PDF가 저장되었습니다.")

        except Exception as e:
            self.update_log(f"[오류] {e}\n")

    # 페이지 상단에 전화번호와 학원 로고 추가
    def add_header(self, pdf, width, height, phone, font_name):
        logo_path = os.path.join(self.resources_path, f"academy_logo.png")
        pdf.setFont(font_name, 9)
        pdf.drawString(30, height - 30, f"TEL : {phone}")

        # 로고 파일이 존재하는 경우만 표시
        if os.path.exists(logo_path):
            pdf.drawImage(logo_path, 30, height - (30+45+9), width=97, height=45)
    
    # 페이지 하단에 페이지 번호 추가
    def add_footer(self, pdf, width, height, page_number, font_name):
        pdf.setFont(font_name, 8)
        footer_text = f"- {page_number} -"
        text_width = pdf.stringWidth(footer_text, font_name, 8)
        x_position = (width - text_width) / 2  # 가운데 정렬
        y_position = 30  # 페이지 하단에서 30pt 위에 위치
        pdf.drawString(x_position, y_position, footer_text)
        
if __name__ == "__main__":
    # PyQt5 애플리케이션 실행
    app = QApplication(sys.argv)
    main_window = MainWindow()
    main_window.show()
    sys.exit(app.exec_())