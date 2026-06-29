# 대시보드 코드 (GitHub 자동 업데이트용)

이 폴더의 **두 파일**이 경영 대시보드를 만드는 코드입니다. 이 파일들을 GitHub에 올려두면,
배포된 `월별공헌이익_산출기.exe` 가 **실행할 때마다 GitHub에서 최신본을 받아** 적용합니다.
→ 대시보드를 고치고 싶으면 **이 파일만 GitHub에서 수정**하면 되고, exe 재배포는 필요 없습니다.

- `build_dashboard.py` — 대시보드 HTML 생성 (탭·표·그래프·전표)
- `month_analysis.py` — '월간 손익분석' 탭 서술 생성

> ⚠️ 실제 금액·재무수치는 이 코드에 **없습니다**(브랜드·채널명·표시 규칙만). input/output 엑셀, 재분배 scheme, CLAUDE.md 등은 올리지 마세요.

---

## 설치 (한 번만)

1. **GitHub 계정** 준비 (없으면 github.com 에서 가입).
2. **새 저장소 생성**: github.com → 우상단 `+` → *New repository*
   - 이름 예: `wj-dashboard`
   - **Public** 선택 (토큰 불필요·가장 간단). *Create repository*.
3. **이 폴더의 2개 파일 업로드**:
   - 저장소 화면 → *Add file* → *Upload files* → `build_dashboard.py`·`month_analysis.py` 드래그 → *Commit changes*.
4. **raw 주소 확인**: 업로드된 `build_dashboard.py` 클릭 → 우측 *Raw* 버튼 → 주소창의 URL이
   `https://raw.githubusercontent.com/<유저>/<레포>/main/build_dashboard.py` 형태.
   → 여기서 **`build_dashboard.py` 앞까지**가 base 주소:
   `https://raw.githubusercontent.com/<유저>/<레포>/main/`
5. 이 **base 주소를 담당자(또는 Claude)에게 전달** → exe 에 한 번만 심고 재빌드.
   - (또는 exe 옆에 `dashboard_update_url.txt` 파일을 만들어 그 안에 base 주소 한 줄만 넣어도 됩니다 — 재빌드 없이 적용.)

## 이후 대시보드 수정

- GitHub 저장소에서 `build_dashboard.py`(또는 `month_analysis.py`)를 **연필(편집) 아이콘**으로 수정 → *Commit*.
- 다음 번 exe 실행부터 자동 반영. (인터넷이 안 되면 exe 내장본으로 정상 동작.)

## 주의

- 이 두 파일은 다른 모듈(`target_analysis`, `parse_ledger_allocated` 등)을 사용합니다. **새로운 import(외부 라이브러리)를 추가하면** exe 내장 범위를 벗어나 실패할 수 있으니, 수정은 기존 함수 로직 내에서 하세요(컬럼·문구·정렬·색상 등은 자유).
- Public 이 꺼려지면 Private 으로 하셔도 됩니다 — 그 경우 exe 가 받을 때 GitHub **읽기 전용 토큰**이 필요하니 담당자에게 알려주세요.
