# 공동 여행 플래너 (travel-planner)

Google 스프레드시트와 Google Apps Script를 기반으로 동작하는 공동 편집형 여행 일정·숙소·교통·예산·체크리스트 관리 웹앱입니다.

> 모든 실제 여행 일정·숙소·예약 정보는 소스코드가 아닌 **Google 스프레드시트**에만 저장됩니다.

---

## CI/CD 자동 빌드 및 배포 (GitHub Actions)

[.github/workflows/deploy.yml](.github/workflows/deploy.yml)을 통해 `main` 브랜치에 `push`하거나 Actions 탭에서 수동 실행(`workflow_dispatch`)할 때 자동으로 검증 및 운영 배포를 수행합니다.

### 파이프라인 동작 흐름

1. **Build & Test (`build-and-test`)**
   - `node scripts/ci-check.js` 실행
   - `appsscript.json` 매니페스트/권한 스코프 검증
   - `Code.js`, `SeedData.js`, `Script.html` 구문 오류 검사
   - `Index.html` 템플릿 구조 및 `Styles.html` CSS 변수/중괄호 검증
   - 인증 토큰·`OWNER_EMAIL` 하드코딩 차단 검사
   - 시드 데이터 및 서버 권한 검증 단위 테스트
   - **실패 시 운영 배포 자동 중단**
2. **Deploy (`deploy`)**
   - `concurrency` 잠금으로 동시 배포 방지
   - GitHub Secrets로 임시 인증 파일 생성 (로그 비노출, 완료 후 즉시 삭제)
   - `clasp push --force`로 Apps Script 소스 6개 업로드
   - 기존 `DEPLOYMENT_ID`에 `[Git커밋SHA] 커밋메시지`로 새 버전 배포 (**기존 웹앱 URL·스프레드시트 데이터·권한 유지**)
   - Job Summary에 Git 커밋 ID ↔ Apps Script 배포 버전 기록

### GitHub Secrets 필수 설정

GitHub 저장소의 **Settings → Secrets and variables → Actions → New repository secret**에 아래 3개를 등록해야 합니다.

| Secret 이름 | 설명 | 로컬에서 값 복사 (PowerShell) |
|---|---|---|
| `CLASPRC_JSON` | `clasp login`으로 생성된 Google OAuth 인증 JSON 전체 | `Get-Content "$HOME\.clasprc.json" -Raw \| Set-Clipboard` |
| `CLASP_JSON` | `travel-planner` 폴더의 `.clasp.json` 파일 내용 전체 | `Get-Content ".\.clasp.json" -Raw \| Set-Clipboard` |
| `DEPLOYMENT_ID` | 기존 운영 웹앱 URL을 유지하는 Deployment ID | `clasp deployments`로 확인한 고정 배포 ID |

### 일상적인 개발 및 배포 방법

```bash
# 1. 최신 코드 받기
git pull origin main

# 2. 코드 수정 후 로컬 CI 검증
node scripts/ci-check.js

# 3. 커밋 및 main 브랜치 푸시 → GitHub Actions 자동 배포
git add .
git commit -m "feat: 변경 내용 요약"
git push origin main
```

---

## 배포 실패 대응 및 이전 버전 롤백

### 인증 오류(`401`, `invalid_grant`) 발생 시
1. 로컬 PC에서 `clasp login` 재실행
2. `Get-Content "$HOME\.clasprc.json" -Raw | Set-Clipboard`로 복사 후 GitHub Secret `CLASPRC_JSON` 갱신
3. 실패한 GitHub Actions 워크플로우에서 **Re-run failed jobs** 클릭

### 이전 버전으로 즉시 복구(롤백)
```bash
# 1. 버전 목록 확인
clasp versions

# 2. 기존 Deployment ID를 이전 정상 버전(예: 7)으로 복구
clasp deploy -i <DEPLOYMENT_ID> -V 7 -d "rollback: @7 버전으로 복구"
```
또는 Apps Script 웹 편집기(`배포 → 배포 관리 → 수정 → 이전 버전 선택`)에서도 즉시 복구할 수 있습니다.
