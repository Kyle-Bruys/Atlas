import streamlit as st
from pptx import Presentation
from pptx.util import Pt
from pptx.dml.color import RGBColor
import random
import io
import zipfile

# 웹페이지 제목 및 설명
st.title("아틀라스 조직학 과제 자동 변환기 🔬")
st.write("여러 개의 PPT 파일을 업로드하면, 각각의 파일에 미세한 위치 이동과 지시선 서식을 적용한 뒤 하나의 ZIP 파일로 묶어 다운로드합니다.")

# 1. 동아리원 15명 고유 스타일 (텍스트 관련 서식 제외, 선 색상 및 굵기만 지정)
styles = {
    "경빈": {"line_color": RGBColor(255, 0, 0), "line_width": Pt(1.5)},
    "준성": {"line_color": RGBColor(0, 0, 255), "line_width": Pt(2.0)},
    "지헌": {"line_color": RGBColor(0, 128, 0), "line_width": Pt(1.0)},
    "대영": {"line_color": RGBColor(255, 165, 0), "line_width": Pt(1.75)},
    "유건": {"line_color": RGBColor(128, 0, 128), "line_width": Pt(2.25)},
    "정원": {"line_color": RGBColor(0, 255, 255), "line_width": Pt(1.25)},
    "호준": {"line_color": RGBColor(255, 20, 147), "line_width": Pt(1.5)},
    "재현": {"line_color": RGBColor(139, 69, 19), "line_width": Pt(2.0)},
    "정민": {"line_color": RGBColor(46, 139, 87), "line_width": Pt(1.0)},
    "수경": {"line_color": RGBColor(70, 130, 180), "line_width": Pt(1.75)},
    "서연": {"line_color": RGBColor(218, 165, 32), "line_width": Pt(2.5)},
    "지윤": {"line_color": RGBColor(220, 20, 60), "line_width": Pt(1.25)},
    "소영": {"line_color": RGBColor(0, 100, 0), "line_width": Pt(1.5)},
    "연정": {"line_color": RGBColor(75, 0, 130), "line_width": Pt(2.0)},
    "호정": {"line_color": RGBColor(105, 105, 105), "line_width": Pt(1.0)}
}

# 2. 다중 파일 업로드 UI
uploaded_files = st.file_uploader(
    "조직학 과제 파일들을 올려주세요 (드래그로 여러 개 동시 선택 가능)", 
    type="pptx", 
    accept_multiple_files=True
)
selected_member = st.selectbox("본인 이름을 선택하세요", list(styles.keys()))

# 3. 개별 변환 및 ZIP 압축 실행
if uploaded_files is not None and len(uploaded_files) > 0:
    if st.button("내 과제물 서식 변환하기"):
        style = styles[selected_member]
        
        # 여러 파일을 담을 ZIP 메모리 버퍼 생성
        zip_buffer = io.BytesIO()
        
        with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zip_file:
            
            # 업로드된 파일들을 하나씩 꺼내서 개별 처리 (병렬적 처리)
            for uploaded_file in uploaded_files:
                prs = Presentation(uploaded_file)
                
                slide_width = prs.slide_width
                slide_height = prs.slide_height
                
                # Jitter(미세 위치 이동) 및 개인 서식 적용 로직
                for slide in prs.slides:
                    for shape in slide.shapes:
                        s_width = getattr(shape, "width", 0)
                        s_height = getattr(shape, "height", 0)
                        
                        # 슬라이드의 80% 이상을 차지하는 거대한 배경 사진은 위치 이동에서 제외
                        if s_width > slide_width * 0.8 or s_height > slide_height * 0.8:
                            continue
                            
                        has_text = getattr(shape, "has_text_frame", False)
                        shape_type = getattr(shape, "shape_type", None)
                        
                        # 텍스트 상자나 선(Type 9)인 경우만 미세 이동
                        if has_text or shape_type == 9:
                            original_left = getattr(shape, "left", None)
                            original_top = getattr(shape, "top", None)
                            
                            if original_left is not None and original_top is not None:
                                # 무작위 미세 이동 (-3 ~ +3 포인트)
                                jitter_x = Pt(random.randint(-3, 3))
                                jitter_y = Pt(random.randint(-3, 3))
                                shape.left = original_left + jitter_x
                                shape.top = original_top + jitter_y
                                        
                            # 선(화살표)인 경우 선택한 학생의 색상과 굵기 적용
                            if shape_type == 9: 
                                if hasattr(shape, "line"):
                                    shape.line.color.rgb = style["line_color"]
                                    shape.line.width = style["line_width"]

                # 개별 변환된 파일을 임시 메모리에 저장
                file_buffer = io.BytesIO()
                prs.save(file_buffer)
                file_buffer.seek(0)
                
                # 원본 파일명 앞에 학생 이름을 붙여서 ZIP 파일 안에 추가
                new_filename = f"{selected_member}_{uploaded_file.name}"
                zip_file.writestr(new_filename, file_buffer.read())
                
        # ZIP 파일 생성 완료 후 다운로드 버튼 활성화
        zip_buffer.seek(0)
        
        st.success("✅ 모든 파일 개별 변환 및 압축 완료! 아래 버튼을 눌러 다운로드하세요.")
        st.download_button(
            label=f"📥 {selected_member}_조직학과제_전체.zip 다운로드",
            data=zip_buffer,
            file_name=f"{selected_member}_조직학과제_전체.zip",
            mime="application/zip"
        )