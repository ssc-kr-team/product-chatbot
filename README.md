# 영구 저장형 제품 챗봇

이 버전은 반영이 안 남는 문제를 해결한 버전입니다.

무엇이 바뀌었나
- 공식 DB 엑셀: 서버 로컬이 아니라 영구 경로(PERSISTENT_ROOT)에 저장
- PDF 추출 후보: JSON 파일이 아니라 SQLite에 저장
- Render 배포 시 Persistent Disk 자동 마운트

핵심 효과
- 서버 재시작 후에도 DB 엑셀 유지
- 서버 재시작 후에도 PDF 후보 유지

기본 관리자 토큰
- korea_lighting_2026

로컬 실행
pip install -r requirements.txt
python app.py

Render 배포
- render.yaml 사용
- 디스크 mountPath: /data
- PERSISTENT_ROOT=/data
