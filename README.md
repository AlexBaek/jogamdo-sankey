# 조감도 — Financial Sankey Generator

재무제표를 업로드하거나 직접 수치를 입력하면 Sankey 차트로 자동 변환합니다.  
PNG / JPG / PDF 다운로드 지원.

## 로컬 실행

```bash
npm install
npm run dev
```

브라우저에서 `http://localhost:5173` 접속

## GitHub Pages 배포

### 방법 1: GitHub Actions 자동 배포 (추천)

1. GitHub에 새 repo 생성 (예: `jogamdo-sankey`)
2. 이 프로젝트를 push:
   ```bash
   git init
   git add .
   git commit -m "initial commit"
   git remote add origin https://github.com/YOUR_USERNAME/jogamdo-sankey.git
   git push -u origin main
   ```
3. GitHub repo → Settings → Pages → Source를 **GitHub Actions**로 선택
4. push하면 자동으로 빌드 & 배포됩니다
5. `https://YOUR_USERNAME.github.io/jogamdo-sankey/` 에서 확인

### 방법 2: 수동 배포 (gh-pages)

```bash
npm run build
npm run deploy
```

## 설정

`vite.config.js`에서 `base` 값을 repo 이름에 맞게 수정:

```js
base: '/jogamdo-sankey/'  // ← repo 이름
```

커스텀 도메인(가비아 등) 사용 시:
```js
base: '/'
```

## CSV 형식

```csv
구분,항목,금액
매출,제품매출,850000000
매출,상품매출,320000000
매출원가,원재료비,380000000
매출총이익,영업이익,193000000
```
