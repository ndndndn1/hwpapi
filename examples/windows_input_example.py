"""
Windows 입력 파일 경로 사용 예제

이 예제는 Windows 환경에서 HWP 파일을 파싱하는 방법을 보여줍니다.
"""

from HwpApi import hwp_to_json, parse_hwp

# ============================================
# 예제 1: 절대 경로 사용
# ============================================
# Windows 절대 경로로 HWP 파일을 JSON으로 변환
hwp_to_json(
    hwp_path=r"C:\Users\username\Documents\report.hwp",
    json_path=r"C:\Users\username\Documents\report.json"
)

# ============================================
# 예제 2: 네트워크 경로 사용
# ============================================
# 네트워크 공유 폴더의 파일 처리
hwp_to_json(
    hwp_path=r"\\server\share\documents\meeting_notes.hwp",
    json_path=r"\\server\share\documents\meeting_notes.json"
)

# ============================================
# 예제 3: 상대 경로 사용
# ============================================
# 현재 디렉토리 기준 상대 경로
hwp_to_json(
    hwp_path=r".\input\document.hwp",
    json_path=r".\output\document.json"
)

# ============================================
# 예제 4: 파싱 후 데이터 분석
# ============================================
# Windows 경로에서 파일을 읽어 데이터 분석
data = parse_hwp(r"D:\hwp_files\annual_report_2024.hwp")

# 문서 정보 출력
print(f"파일명: {data['metadata']['file_name']}")
print(f"섹션 수: {len(data['sections'])}")
print(f"총 문단 수: {sum(len(s['paragraphs']) for s in data['sections'])}")

# 모든 텍스트 추출
all_text = []
for section in data['sections']:
    for para in section['paragraphs']:
        all_text.append(para['text'])

# 텍스트 파일로 저장 (Windows 경로)
with open(r"C:\output\extracted_text.txt", 'w', encoding='utf-8') as f:
    f.write('\n'.join(all_text))

print(f"텍스트가 추출되었습니다: {len(all_text)} 문단")

# ============================================
# 예제 5: 다양한 드라이브 사용
# ============================================
# C 드라이브
hwp_to_json(r"C:\Documents\file1.hwp")

# D 드라이브
hwp_to_json(r"D:\Work\Projects\file2.hwp", r"D:\Work\Projects\file2.json")

# E 드라이브 (USB, 외장 하드 등)
hwp_to_json(r"E:\Backup\file3.hwp", r"E:\Backup\file3.json")

# ============================================
# 예제 6: 한글 경로 사용
# ============================================
# 한글이 포함된 Windows 경로
hwp_to_json(
    hwp_path=r"C:\Users\사용자\문서\보고서.hwp",
    json_path=r"C:\Users\사용자\문서\보고서.json"
)

# ============================================
# 예제 7: 에러 처리 포함
# ============================================
import os

input_path = r"C:\Documents\important_document.hwp"
output_path = r"C:\Documents\important_document.json"

try:
    # 파일 존재 확인
    if not os.path.exists(input_path):
        print(f"파일을 찾을 수 없습니다: {input_path}")
    else:
        # 출력 디렉토리 생성
        os.makedirs(os.path.dirname(output_path), exist_ok=True)

        # 변환 실행
        result = hwp_to_json(input_path, output_path)
        print(f"변환 완료: {result}")

except Exception as e:
    print(f"오류 발생: {e}")

# ============================================
# 예제 8: 여러 파일 일괄 처리
# ============================================
from pathlib import Path

# Windows 경로에서 모든 HWP 파일 찾기
input_dir = Path(r"C:\Documents\HWP_Files")
output_dir = Path(r"C:\Documents\JSON_Output")

# 출력 디렉토리 생성
output_dir.mkdir(parents=True, exist_ok=True)

# 모든 .hwp 파일 처리
if input_dir.exists():
    for hwp_file in input_dir.glob("*.hwp"):
        json_file = output_dir / f"{hwp_file.stem}.json"
        try:
            hwp_to_json(str(hwp_file), str(json_file))
            print(f"✓ {hwp_file.name} → {json_file.name}")
        except Exception as e:
            print(f"✗ {hwp_file.name} - 오류: {e}")
else:
    print(f"디렉토리를 찾을 수 없습니다: {input_dir}")
