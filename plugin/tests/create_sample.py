"""테스트용 샘플 Excel 파일 생성."""
import openpyxl
from pathlib import Path

OUT = Path(__file__).parent / "sample_data.xlsx"

wb = openpyxl.Workbook()

# 시트 1: 개요
ws1 = wb.active
ws1.title = "회사 소개"
ws1.append(["항목", "내용"])
ws1.append(["회사명", "ABC 테크놀로지"])
ws1.append(["설립연도", "2010"])
ws1.append(["임직원", "350명"])
ws1.append(["주요사업", "AI 솔루션, 클라우드 서비스"])
ws1.append(["비전", "2030 글로벌 Top 10 AI 기업"])

# 시트 2: 실적
ws2 = wb.create_sheet("연간 실적")
ws2.append(["연도", "매출(억)", "영업이익(억)", "성장률(%)"])
ws2.append(["2021", 1200, 180, 15])
ws2.append(["2022", 1450, 230, 21])
ws2.append(["2023", 1800, 310, 24])
ws2.append(["2024", 2300, 420, 28])

# 시트 3: 사업부
ws3 = wb.create_sheet("사업부 현황")
ws3.append(["사업부", "인원", "매출비중(%)", "주요제품"])
ws3.append(["AI 솔루션", 120, 45, "GPT 기반 챗봇, 이미지 인식"])
ws3.append(["클라우드", 90, 30, "SaaS 플랫폼, 데이터레이크"])
ws3.append(["컨설팅", 60, 15, "디지털 전환 컨설팅"])
ws3.append(["R&D", 80, 10, "차세대 AI 연구"])

wb.save(str(OUT))
print(f"샘플 파일 생성: {OUT}")
