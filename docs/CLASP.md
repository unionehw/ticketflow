# clasp로 Apps Script 연결하기

로컬 `src/` 폴더의 코드를 Apps Script 프로젝트로 올리고(push), 웹앱으로 배포하는 순서예요.
확인한 clasp 버전: **3.4.1**

```
src/                 ← clasp가 올리는 폴더 (rootDir)
├── Code.gs
├── Index.html       ← 관리자 대시보드 (doGet이 이 이름으로 찾음)
├── Checkin.html     ← QR 입장 체크 화면
└── appsscript.json  ← 매니페스트 (시간대, 런타임, 웹앱 설정)
```

---

## 1. 처음 한 번만

### 1-1. clasp 설치

```bash
node -v        # Node.js 20 이상
npm install -g @google/clasp
clasp --version
```

### 1-2. Apps Script API 켜기

https://script.google.com/home/usersettings → **Google Apps Script API** 를 **사용**으로 변경.
꺼져 있으면 `clasp push`가 "User has not enabled the Apps Script API" 오류를 내요.

### 1-3. 로그인

```bash
clasp login
```

브라우저가 열리면 **폼 응답 스프레드시트를 소유한 구글 계정**으로 로그인하고 권한을 허용해요.
인증 정보는 `~/.clasprc.json`에 저장돼요. 이 파일은 비밀번호와 같으니 절대 공유·커밋하지 마세요.

```bash
clasp show-authorized-user   # 로그인된 계정 확인
```

### 1-4. 바인딩 스크립트 만들고 ID 복사

CueOn은 스프레드시트에 붙어 있는(바인딩) 스크립트라서, `clasp create`가 아니라 시트에서 만들어야 해요.

1. 폼 응답 스프레드시트 → **확장 프로그램 → Apps Script**
2. 편집기가 열리면 프로젝트 이름을 `CueOn`로 바꾸고 저장
3. 왼쪽 ⚙️ **프로젝트 설정 → ID → 스크립트 ID** 복사

### 1-5. `.clasp.json` 만들기

```bash
cp .clasp.json.example .clasp.json
```

`.clasp.json`의 `scriptId`에 복사한 ID를 넣어요. 이 파일은 `.gitignore`에 들어 있어서 커밋되지 않아요.

```json
{
  "scriptId": "1AbC...xyz",
  "rootDir": "src"
}
```

### 1-6. 첫 push

> ⚠️ `clasp push`는 Apps Script 쪽 파일을 **로컬 내용으로 덮어써요.** 편집기에서 직접 고친 코드가 있다면 먼저 `clasp pull`로 받아서 비교하세요.

```bash
clasp status        # 올라갈 파일 목록 확인 (4개여야 정상)
clasp push          # 매니페스트 덮어쓰기 확인이 뜨면 y
```

push 후 편집기를 새로고침하면 `Code`, `Index`, `Checkin`, (설정에서 보이게 하면) `appsscript.json`이 보여요.
기본으로 있던 `코드.gs`/`Code.gs`의 `myFunction`은 덮어써져요.

그다음 [SETUP.md](SETUP.md)의 **4. 설치 5~10단계**(초기 설정, 트리거, 기존 응답 가져오기)를 진행해요.

---

## 2. 웹앱 배포 (처음 한 번)

웹앱 접근 설정은 `appsscript.json`에 들어 있어요: 실행 계정 **나(USER_DEPLOYING)**, 액세스 **모든 사용자(ANYONE_ANONYMOUS)**. 대신 앱 안의 CueOn 로그인으로 막아요. 배포 전에 시트 메뉴 **CueOn → 관리자 계정 추가**로 계정을 먼저 만들어 두세요.

**방법 A — 편집기에서 (처음엔 이쪽을 추천)**
배포 → 새 배포 → 유형 **웹 앱** → 배포. 권한 승인 후 나오는 `.../exec` 주소가 관리자 대시보드예요.

**방법 B — clasp로**

```bash
clasp create-version "v1 MVP"        # 버전 번호가 출력됨 (예: 1)
clasp create-deployment -V 1 -d "운영"
clasp list-deployments               # 배포 ID 확인 (@HEAD가 아닌 쪽)
```

배포 ID를 메모해 두세요. 이후 업데이트에 계속 써요.

> 🔑 **QR은 이 웹앱 주소를 가리켜요.** 확정 메일을 보내기 시작한 뒤에 "새 배포"를 만들면 주소가 바뀌어서
> 이미 발송된 QR이 엉뚱한 배포로 연결될 수 있어요. 코드를 고칠 때는 **항상 기존 배포를 새 버전으로 업데이트**하세요.
> (더 안전하게 하려면 설정 시트 `웹앱주소`에 운영 배포 주소를 직접 적어 두세요.)

---

## 3. 코드 수정 후 반영

```bash
# 1) 로컬에서 src/ 수정
# 2) Apps Script에 올리기
clasp push

# 3) 웹앱에 반영 (push만으로는 웹앱이 안 바뀜)
clasp create-version "입장 화면 문구 수정"     # 새 버전 번호 확인 (예: 2)
clasp update-deployment <배포ID> -V 2 -d "운영"

# 4) GitHub에도 기록
git add src && git commit -m "fix: 입장 화면 문구 수정" && git push
```

편집기에서 하려면: 배포 → **배포 관리** → 연필(수정) → 버전 **새 버전** → 배포.

| 명령 | 언제 |
|---|---|
| `clasp push` | 코드를 Apps Script에 올릴 때. 시트 메뉴·트리거는 바로 새 코드로 동작 |
| `clasp push --watch` | 개발 중 저장할 때마다 자동 push |
| `clasp pull` | 편집기에서 직접 고친 걸 로컬로 가져올 때 |
| `clasp open-script` | 브라우저에서 편집기 열기 |
| `clasp tail-logs` | 실행 로그 보기 (GCP 프로젝트 연결 필요) |

> 웹앱의 **테스트 배포**(`/dev` 주소)는 항상 최신 push된 코드로 동작해요. 배포 전 확인용으로 쓰고, QR·북마크에는 `/exec` 주소만 쓰세요.

---

## 자주 나는 오류

| 메시지 | 해결 |
|---|---|
| `User has not enabled the Apps Script API` | 1-2단계. 켠 뒤 몇 분 기다렸다 재시도 |
| `Project settings not found` | 레포 루트에 `.clasp.json`이 없음 → 1-5단계 |
| `Request contains an invalid argument` | `scriptId` 오타, 또는 다른 계정으로 로그인됨 → `clasp show-authorized-user` |
| 웹앱이 옛날 코드로 동작 | push만 하고 배포 버전을 안 올림 → 3단계 |
