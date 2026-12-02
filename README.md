# 제주한라대학교 AID사업단 업무 진행 관리 도구 — Vercel 버전

## 웹 업무관리 도구 — 두 가지 배포 버전

| 구분 | GitHub 소스 | 접속 주소 | 서버 저장소 |
| --- | --- | --- | --- |
| 기존 ChatGPT Sites 버전 | [main 브랜치](https://github.com/yesissho/Halla-Univ.-Process/tree/main) | [ChatGPT 사이트](https://halla-aid-work-1110.sweetmyrtle1.chatgpt.site/) | Cloudflare D1 |
| 독립 Vercel 버전 | [vercel 브랜치](https://github.com/yesissho/Halla-Univ.-Process/tree/vercel) | [Vercel 사이트](https://halla-aid-work-copy.vercel.app/) | Vercel Private Blob |

Vercel 버전은 ChatGPT 계정 없이 접속할 수 있으며 앱 자체 사번·비밀번호 인증은 유지합니다. 두 버전의 계정과 문서 데이터는 서로 공유하지 않습니다. 기존 문서를 옮기려면 기존 사이트에서 JSON 백업 후 Vercel에서 사번을 새로 등록하고 JSON 복원합니다.

## Vercel 설치 및 배포

1. 저장소의 `vercel` 브랜치를 선택합니다. 기존 `main` 브랜치는 ChatGPT Sites용입니다.
2. Vercel 프로젝트에 **Private Blob** 저장소를 연결하여 `BLOB_READ_WRITE_TOKEN` 환경변수를 설정합니다. 실제 토큰은 GitHub에 올리지 않습니다.
3. Framework: Other / Node.js: 24.x / Install Command: `npm install` / Build Command: `npm run build` / Output Directory: `public`.
4. ChatGPT 계정 없이 접근하도록 Vercel 자체 배포 보호 설정을 확인합니다. 앱 자체 사번 인증을 해제하지 않습니다.
5. 배포 후 계정 등록, 로그인, 문서 생성, 수정, 저장, 재조회 및 로그아웃을 확인합니다.

현재 운영 사이트는 직접 소스 업로드 방식으로 배포되었으며, GitHub 자동 배포는 아직 연결하지 않았습니다.

## 소스 구성

- `api/handler.js`: Vercel 서버 API, Private Blob 연결, ETag 조건부 저장 및 자동 재시도.
- `vercel.json`: Vercel 빌드 및 라우팅 설정.
- `scripts/build.mjs`: 서버 및 정적 웹 자산 빌드.
- `src/`: 로그인 화면과 업무관리 화면.
- `worker/index.js`: 기존 인증 및 업무관리 API 로직.
- `tests/vercel-smoke.mjs`: 실서버 API 테스트. 승인된 테스트 환경에서만 `QA_BASE_URL=https://테스트주소 QA_CONFIRM=yes node tests/vercel-smoke.mjs` 실행. 테스트용 계정이 생성되며 테스트 문서는 종료 시 삭제됩니다.

## 검증 상태

2026-12-02 운영 배포 `dpl_Hs7nfYxbrtStTwrf6jUnLwkUw4DF`에서 신규 등록, 로그인, 문서 생성·반복 저장 5회, 저장 데이터 재조회, 충돌 방지, 로그아웃, 재로그인 후 데이터 유지, 비로그인 접근 차단 API 테스트를 통과했습니다. 브라우저 버튼 클릭 전수 테스트 및 실제 직원 신원 확인은 미완료입니다.

이 저장소는 공개 저장소입니다. 실제 업무 자료, 개인정보, 운영 계정 비밀번호, 데이터베이스 및 저장소 인증키는 올리지 않습니다. 공개 테스트 계정에는 실제 자료를 저장하지 마세요.

## 기존 버전 및 Windows 도구

원본 ChatGPT Sites 버전과 Windows 도구 설명은 [main 브랜치 README](https://github.com/yesissho/Halla-Univ.-Process/blob/main/README.md)를 참고하세요.

## 테스트 계정

공개 체험 전용입니다. 누구나 접근할 수 있으므로 실제 업무 문서나 개인정보를 넣지 마세요. 아래 계정은 사용자 지정 정보이며 현재 로그인 가능 여부를 별도로 검증하지 않았습니다.

- 아이디: `267331`
- 비밀번호: `chuchu267331`
