# 제주 로컬루트

도민이 가는 로컬맛집과 명소를, 이동 30분 이내의 하루 코스로 AI가 추천하는 웹앱 프로젝트입니다.
제주 콘텐츠 AI 부트캠프 3기 자율 주제 프로젝트이며, 지금은 기획 단계입니다.

## 폴더 구성

| 경로 | 내용 |
|---|---|
| `제주_로컬루트_기획안.pptx` | 기획 발표 자료 21장 (발표 메모 포함) |
| `카드뉴스/` | 인스타그램 홍보용 카드뉴스 9장 (1080×1350 PNG) |
| `assets/qr/` | 맛집 12곳의 카카오맵 장소 페이지 QR 코드 |
| `assets/photos/` | 제철음식 사진 (위키미디어 공용, CC 라이선스) |
| `scripts/` | PPT·카드뉴스·QR을 다시 만드는 PowerShell 스크립트 |

## 핵심 내용

- **타깃:** 2030 혼행·커플 여행자
- **로컬 기준:** 도민 단골, 프랜차이즈 제외, 향토·제철 음식, 관광버스 동선 밖. 이 중 2개 이상을 충족한 곳만 등록합니다.
- **조사:** 맛집 12곳과 명소 8곳의 카카오맵·구글 평점과 리뷰 수 (2026년 12월 14일 확인)
- **하루 코스 6개:** 제주시, 동부, 남동부, 서귀포, 남서부, 서부

## 스크립트 사용법

Windows PowerShell 5.1과 PowerPoint가 필요합니다.
스크립트 안의 파일 경로는 만들 때 쓴 임시 폴더를 가리키므로, 실행 전에 이 저장소의 `assets/` 경로로 바꿔야 합니다.

```powershell
powershell -ExecutionPolicy Bypass -File scripts\qr.ps1 -OutDir assets\qr
powershell -ExecutionPolicy Bypass -File scripts\build_deck.ps1
powershell -ExecutionPolicy Bypass -File scripts\build_cards.ps1
```

## 알아 둘 점

- 하루 코스의 이동 시간은 거리로 잡은 예상치이며, 길찾기로 확인하지 않았습니다.
- 협찬 리뷰 수는 직접 세지 못해, 블로그 리뷰 비중을 참고 지표로 썼습니다.
- 제철 시기는 대략적인 기준입니다.
- 사진 저작자와 라이선스는 발표 자료 마지막 장 「사진 출처」에 있습니다. CC BY·CC BY-SA 사진은 저작자 표시가 조건입니다.
