# TJ 디자인 공통 기준 (사본)

> 원본: 세컨드 브레인 프로젝트 /mnt/project-files/standards/DESIGN.md, 기준일 2026-12-21. 고칠 때는 원본을 먼저 고치고 7개 앱 저장소 사본을 같이 맞춰요.
> **이 앱의 색·글꼴(아래 6번 표, 실제 값은 코드)이 이 파일보다 먼저예요.** 화면을 만들거나 고치기 전에 이 파일을 읽어요.
> 3·5번의 경로(audits/, infowork-design/, travel-kit/, index/, design-refs/, 메모리)는 저장소가 아니라 세컨드 브레인 프로젝트 안의 위치예요.

## 1. 공통 결
흰 바탕 또는 **크림 바탕**(#F8F3EA, 카드 #FFFDF8)에 **남색 하나, 강조는 주황 하나**. 꾸밈은 줄이고 표·숫자·버튼이 잘 읽히게. 연출은 그림·애니 느낌보다 **실사진 느낌 + 절제된 카메라 움직임**.

| 이름 | 값 | 어디에 |
|---|---|---|
| navy | #1D2747 | 제목, 고른 탭·칩, 구역 표시 |
| accent | #E2622B (버튼 #C24B16) | 실행 버튼 하나만, 한 화면에 한두 곳 |
| bg / surface (크림) | #F8F3EA / #FFFDF8 | 양쌤·배구·AI:PAPS·스코어 바탕 / 카드 |
| ink / muted | #222831 / #5F6B7A | 본문 / 보조 글자 |
| line / th / soft | #9AA0AE·#D3D9E1 / #E3E7EF / #F6F7FA | 표 테두리 / 머리칸 / 상자·항목칸 |
| ok / warn / bad | #1F7A45 / #A85400 / #C4282D | 상태 표시에만 |

- 모서리 0~4px(버튼 8px까지), 그림자 없음 또는 아주 옅게. 구역은 가는 줄이나 회색 띠로.
- 글꼴: **앱에 정한 글꼴을 그대로 써요**(대부분 본문 IBM Plex Sans KR + 앱마다 제목·숫자 글꼴, 아래 6번 표). 새 앱·문서만 Pretendard 계열. 숫자 표는 tabular-nums. 특색 글꼴(주아·Black Han Sans 등)은 앱 이름·제목·큰 숫자에만.
- 다크 모드·여러 테마가 있는 앱은 같은 역할(바탕·글자·강조·선)을 어둡게 바꿔 맞춰요. 새 역할 색을 따로 만들지 않아요.
- 화면: 본문 16px(입력칸 16px 이상), 버튼 높이 44px 이상, 한 줄 80자 안쪽.
- 움직임: 필요한 곳만, 대부분 0.3초 이내 ease-out, '움직임 줄이기' 설정 존중.
- 이모지·아이콘은 없어도 되면 빼요.

## 2. 하지 않는 것 (AI 티)
보라색 그라데이션·네온, 장식 그라데이션, 유리 블러, 큰 그림자, 한글 가짜 기울임, 똑같은 둥근 카드 반복, 크림+세리프+테라코타 / 검정+형광 하나 같은 기본값 묶음, 신문 흉내(가는 줄·빽빽한 단), 영어 대문자 꼬리표·'A · B · C' 나열·가짜 01·02·03 번호·버튼 끝 →, 섹션마다 스르륵 등장·모든 카드 호버.
전체 점검 목록: app-audit-report 스킬 'AI 티 점검 목록'.

## 3. 쓰임별 결 (TJ가 고른 세 가지)
| 쓰임 | 결 | 기준 시안 |
|---|---|---|
| 학생·수업 앱 | '체육관 기록지': 고른 칩·탭 남색, 실행 버튼만 주황 단색, 메뉴 한 줄 | AI:PAPS B안(PR #24, 11-26), audits/smart-paps-ai-design/ |
| 학교 업무 프로그램 | '업무관리시스템형'(에듀파인·나이스 결): 남색 제목줄+회색 구역 메뉴, 왼쪽 회색 항목칸 서식 표, 모서리 2px, 이모지 없음 | infowork-design/ (12-03) |
| 보고서·일정표·문서 | '공문서 깔끔함 + 기록지 표': 표지 줄, 번호 구역 제목, '한눈에' 상자(연회색+왼쪽 남색 줄), ※ 확인 필요 표시 | travel-kit/07-디자인서식.md (나)·(다) |
| 예외 | 양쌤 /tour/ 배경은 프로필 그림 같은 애니 느낌, 시상식 연출은 실사진 느낌 | 메모리 yangssaem-scroll-playback, leaderboard-ceremony |

## 4. 새 화면 만드는 순서
1. 이 파일과 앱 저장소 디자인 규칙을 읽어요.
2. **두 안 비교**(새 화면·새 사이트만, 문구·색 작은 수정은 제외): A안 = 공식 frontend-design 스킬 순서(계획→검토→만들기→장식 하나 빼기), B안 = 기존 결 그대로. 휴대폰(390×844)·PC(1280×800) 나란히 미리보기 → TJ가 골라요.
3. 대담한 곳은 한 군데만, 다 만들면 장식 하나를 빼 봐요.
4. 만든 뒤 app-audit-report의 AI 티 목록으로 점검.

## 5. 참고 자료 (공통 기준에 섞지 않음)
- 복붙 요청문 묶음(임용용): index/guides/design-prompts-imyong.md
- 남의 디자인 정리 7개(IBM·SAP·Oracle·Notion 등, 참고만, 이용 조건 B-042): design-refs/getdesign/
- 차트: 메모리 chart-preview-rule.md, index/guides/chart-picker.md

## 6. 앱별 색과 글꼴 (각 저장소 코드가 기준, 2026-12-21 main에서 확인)
앱 색이 이 파일보다 먼저예요. 아래는 찾기 쉽게 적은 요약이고, 정확한 값은 코드의 CSS 변수(:root 등)를 봐요.

| 앱 (저장소) | 바탕 | 주색 / 강조 | 글꼴 | 테마 |
|---|---|---|---|---|
| 양쌤스튜디오 홈 (yangssaem, pai-studio-website/index.html) | 크림 #F8F3EA, 카드 #FFFDF8 | 남색 #1D2747 / 주황 #D9581F(누름 #C24B16) | 본문 IBM Plex Sans KR, 제목 Jua, 영문 Archivo, 숫자 JetBrains Mono | 밝은 한 가지 |
| 9인제 배구 (Volleyball-simulation-dashboard, index.html) | 기본 :root는 어두운 #0A0B0D, 코트 테마 크림 #F8F3EA | 남색 #1D2747 / 주황 #E2622B·#FF9570(어두울 때) | IBM Plex Sans KR, Jua, Archivo, JetBrains Mono | 여러 테마 |
| AI:PAPS (SMART-PAPS, src/App.jsx) | 크림 #F8F3EA(체육관 기록지) 외 테마 | 남색 #1D2747 / 주황 #E2622B·#C24B16 | IBM Plex Sans KR, 앱 이름 Jua(--display-fun), Archivo, JetBrains Mono | 여러 테마 |
| 스코어 대시보드 (leaderboard, src/) | 크림 #F8F3EA, 카드 #FFFDF8 | 남색 #1D2747 / 주황 #E2622B, 금 #C9A227(시상) | IBM Plex Sans KR, Jua, JetBrains Mono | 밝은 한 가지 |
| 콕N빵 (Cok.N.BBang, index.html) | 밝은 #EDF2EF / 어두운 #0C1311 | 코트 초록 #1E6A52 / 금 #E0B634, 진행 중 #D4452A | IBM Plex Sans KR, 제목 Black Han Sans, 숫자 Saira Condensed | 밝음·어두움 |
| 문코칭 (sentencecoaching, index.html) | 밝은 #F2F5F3 / 어두운 #0B100E | 초록 #0E6B57 / 노랑 #F1C232, 영역별 색(dA·dC·dE·dP) | IBM Plex Sans KR, 제목 Black Han Sans, IBM Plex Mono | 밝음·어두움 |
| 조인트온무브 (joint-on-move, src/) | #F3F6F9, 패널 흰색, 촬영 화면 #0B1220 | 청록 #0F766E / 상태 ok·warn·bad | 시스템 글꼴(system-ui·Noto Sans KR) | 밝은 한 가지 |

콕N빵·문코칭·조인트온무브는 일부러 정한 색이라 공통 남색·주황으로 바꾸지 않아요(바꾸려면 화면이 바뀌는 큰 작업이라 계획부터).

## 추가 확인
- 6번 표는 2026-12-21 각 저장소 main의 CSS 변수와 많이 쓰인 색을 세어 적었어요. 양쌤 하위 앱(/trip·/studyroom·/gichul·/mech3d·/latte·/tour)의 색은 넣지 않았어요.
- 배구·AI:PAPS는 테마가 여럿이라 어느 테마가 처음 뜨는지는 화면으로 확인하지 않았어요.
