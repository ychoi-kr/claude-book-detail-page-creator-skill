#!/usr/bin/env python3
"""
PPT 템플릿에 문구를 채우는 스크립트

핵심 원칙:
1. 템플릿의 원본 서식을 절대 변경하지 않는다
2. placeholder 텍스트를 찾아서 run 레벨에서 서식을 보존하며 교체한다
3. 슬라이드를 복제할 때는 XML 레벨에서 deepcopy를 사용한다
"""

import sys
from pathlib import Path
from pptx import Presentation
from copy import deepcopy


def replace_text_preserve_format(shape, old_text, new_text):
    """
    텍스트를 교체하되 원본 서식을 완전히 보존한다.
    
    Args:
        shape: pptx shape 객체
        old_text: 교체할 텍스트 (예: "{{문구}}", "{{page}}")
        new_text: 새로운 텍스트
    """
    if not shape.has_text_frame:
        return False
    
    if old_text not in shape.text:
        return False
    
    # 첫 번째 run의 서식 저장
    first_para = shape.text_frame.paragraphs[0]
    if not first_para.runs:
        return False
        
    first_run = first_para.runs[0]
    font_size = first_run.font.size
    font_name = first_run.font.name
    font_bold = first_run.font.bold
    font_italic = first_run.font.italic
    
    # 텍스트 프레임 초기화
    shape.text_frame.clear()
    p = shape.text_frame.paragraphs[0]
    run = p.add_run()
    run.text = new_text
    
    # 서식 복원
    if font_size:
        run.font.size = font_size
    if font_name:
        run.font.name = font_name
    if font_bold is not None:
        run.font.bold = font_bold
    if font_italic is not None:
        run.font.italic = font_italic
    
    return True


def fill_template(template_path, output_path, slides_data):
    """
    PPT 템플릿을 채운다.
    
    Args:
        template_path: 템플릿 파일 경로
        output_path: 출력 파일 경로
        slides_data: 슬라이드별 데이터 리스트
            [
                {"text": "문구", "page_left": "15", "page_right": "40"},
                ...
            ]
    """
    prs = Presentation(template_path)
    original_slide = prs.slides[0]
    
    # 첫 번째 슬라이드 채우기
    for shape in original_slide.shapes:
        if replace_text_preserve_format(shape, "{{문구}}", slides_data[0]["text"]):
            continue
        if "{{page_num_left}}" in shape.text:
            replace_text_preserve_format(shape, "{{page_num_left}}", slides_data[0]["page_left"])
        elif "{{page_num_right}}" in shape.text:
            replace_text_preserve_format(shape, "{{page_num_right}}", slides_data[0]["page_right"])
    
    # 나머지 슬라이드 복제 및 채우기
    for i in range(1, len(slides_data)):
        # 같은 레이아웃으로 새 슬라이드 추가
        slide_layout = original_slide.slide_layout
        new_slide = prs.slides.add_slide(slide_layout)
        
        # 기존 shape 제거
        for shape in list(new_slide.shapes):
            sp = shape.element
            sp.getparent().remove(sp)
        
        # 원본 슬라이드의 shape를 deepcopy로 복제
        for shape in original_slide.shapes:
            el = deepcopy(shape.element)
            new_slide.shapes._spTree.append(el)
        
        # 텍스트 교체
        for shape in new_slide.shapes:
            if not shape.has_text_frame:
                continue
            
            # 문구 교체
            if slides_data[0]["text"] in shape.text:
                replace_text_preserve_format(shape, slides_data[0]["text"], slides_data[i]["text"])
                continue
            
            # 페이지 번호 교체
            if slides_data[0]["page_left"] in shape.text:
                replace_text_preserve_format(shape, slides_data[0]["page_left"], slides_data[i]["page_left"])
            elif slides_data[0]["page_right"] in shape.text:
                replace_text_preserve_format(shape, slides_data[0]["page_right"], slides_data[i]["page_right"])
    
    prs.save(output_path)
    return output_path


if __name__ == "__main__":
    if len(sys.argv) < 3:
        print("Usage: python fill_ppt_template.py <template_path> <output_path> <json_data>")
        print("\nExample:")
        print('  python fill_ppt_template.py template.pptx output.pptx \'[{"text":"문구1","page_left":"15","page_right":"40"},{"text":"문구2","page_left":"123","page_right":"189"}]\'')
        sys.exit(1)
    
    import json
    template_path = sys.argv[1]
    output_path = sys.argv[2]
    slides_data = json.loads(sys.argv[3])
    
    result = fill_template(template_path, output_path, slides_data)
    print(f"✅ PPT 생성 완료: {result}")
