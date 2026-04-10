# 최종 운영형 제품 챗봇

포함 기능
- 고객 + 내부직원 공용 챗봇형 웹페이지
- 검색 / 비교 / 추천 / 대체품 추천
- 우리 회사 제품 우선 추천
- 설명형 답변
- 관리자 토큰 기반 권한
- 공식 DB 엑셀 업로드
- 우리회사/경쟁사 PDF 사양서 업로드
- PDF 자동 추출 → 검토 후보 저장 → 승인 후 DB 반영

기본 관리자 토큰
- korea_lighting_2026

실행
pip install -r requirements.txt
python app.py

접속
http://localhost:8000

관리자 사용
1. 관리자 토큰 입력
2. 공식 DB 엑셀 업로드 또는 PDF 사양서 업로드
3. 검토 후보 확인
4. upsert / append / update 방식으로 반영
