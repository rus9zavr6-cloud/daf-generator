# 🚀 GitHub Workflows для добавления в репозиторий

Из-за ограничений прав GitHub App, workflows нужно добавить вручную через GitHub UI.

## 📋 Инструкция

### Шаг 1: Перейдите в ваш репозиторий
https://github.com/rus9zavr6-cloud/daf-generator

### Шаг 2: Добавьте workflows

**Способ A:** Actions → "Set up a workflow yourself"
**Способ B:** Create new file → `.github/workflows/ci.yml`

---

## 📄 Файл 1: `.github/workflows/ci.yml`

```yaml
name: CI/CD Pipeline

on:
  push:
    branches: [ main, develop ]
  pull_request:
    branches: [ main ]

env:
  NODE_VERSION: '20'

jobs:
  # Test Job
  test:
    name: 🧪 Test & Quality Check
    runs-on: ubuntu-latest
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 🔧 Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: ${{ env.NODE_VERSION }}
          cache: 'npm'

      - name: 📥 Install Dependencies
        run: npm ci

      - name: 🔍 Type Check
        run: npm run type-check

      - name: 🧹 ESLint Check
        run: npm run lint

      - name: 🧪 Run Tests
        run: npm run test:ci

      - name: 📊 Upload Coverage to Codecov
        uses: codecov/codecov-action@v4
        with:
          directory: ./coverage
          flags: unittests
          name: codecov-umbrella
          fail_ci_if_error: false

  # Build Job
  build:
    name: 🔨 Build Application
    runs-on: ubuntu-latest
    needs: test
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 🔧 Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: ${{ env.NODE_VERSION }}
          cache: 'npm'

      - name: 📥 Install Dependencies
        run: npm ci

      - name: 🔨 Build Project
        run: npm run build

      - name: 📤 Upload Build Artifacts
        uses: actions/upload-artifact@v4
        with:
          name: dist
          path: dist/
          retention-days: 1

  # Security Audit
  security:
    name: 🔒 Security Audit
    runs-on: ubuntu-latest
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 🔧 Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: ${{ env.NODE_VERSION }}

      - name: 🔍 NPM Security Audit
        run: npm audit --audit-level high

      - name: 🔍 Check for Known Vulnerabilities
        uses: snyk/actions/node@master
        continue-on-error: true
        env:
          SNYK_TOKEN: ${{ secrets.SNYK_TOKEN }}

  # Deploy to Cloudflare Pages (Production)
  deploy-production:
    name: 🚀 Deploy to Production
    runs-on: ubuntu-latest
    needs: [test, build]
    if: github.ref == 'refs/heads/main' && github.event_name == 'push'
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 📥 Download Build Artifacts
        uses: actions/download-artifact@v4
        with:
          name: dist
          path: dist/

      - name: 🚀 Deploy to Cloudflare Pages
        uses: cloudflare/pages-action@v1
        with:
          apiToken: ${{ secrets.CLOUDFLARE_API_TOKEN }}
          accountId: ${{ secrets.CLOUDFLARE_ACCOUNT_ID }}
          projectName: daf-generator
          directory: dist
          gitHubToken: ${{ secrets.GITHUB_TOKEN }}

  # Deploy to Staging (Develop branch)
  deploy-staging:
    name: 🧪 Deploy to Staging
    runs-on: ubuntu-latest
    needs: [test, build]
    if: github.ref == 'refs/heads/develop' && github.event_name == 'push'
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 📥 Download Build Artifacts
        uses: actions/download-artifact@v4
        with:
          name: dist
          path: dist/

      - name: 🧪 Deploy to Staging Environment
        uses: cloudflare/pages-action@v1
        with:
          apiToken: ${{ secrets.CLOUDFLARE_API_TOKEN }}
          accountId: ${{ secrets.CLOUDFLARE_ACCOUNT_ID }}
          projectName: daf-generator-staging
          directory: dist
          gitHubToken: ${{ secrets.GITHUB_TOKEN }}

  # Performance Testing
  performance:
    name: ⚡ Performance Testing
    runs-on: ubuntu-latest
    needs: deploy-production
    if: github.ref == 'refs/heads/main' && github.event_name == 'push'
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: ⚡ Run Lighthouse CI
        uses: treosh/lighthouse-ci-action@v10
        with:
          urls: |
            https://daf-generator.pages.dev
          configPath: './lighthouserc.json'
          uploadArtifacts: true
          temporaryPublicStorage: true
```

---

## 📄 Файл 2: `.github/workflows/pr-checks.yml`

```yaml
name: PR Quality Checks

on:
  pull_request:
    branches: [ main, develop ]

jobs:
  # Quick validation for PR
  validate:
    name: 🔍 PR Validation
    runs-on: ubuntu-latest
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4
        with:
          # Fetch full history for better diff analysis
          fetch-depth: 0

      - name: 🔧 Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: '20'
          cache: 'npm'

      - name: 📥 Install Dependencies
        run: npm ci

      - name: 🔍 Type Check
        run: npm run type-check

      - name: 🧹 Lint Changed Files
        run: |
          # Get list of changed TypeScript files
          git diff --name-only origin/main...HEAD | grep -E '\.(ts|tsx)$' | xargs -r npm run lint

      - name: 🧪 Run Tests with Coverage
        run: npm run test:coverage

      - name: 🔨 Test Build Process
        run: npm run build

      - name: 📊 Comment Coverage Report
        uses: romeovs/lcov-reporter-action@v0.3.1
        with:
          github-token: ${{ secrets.GITHUB_TOKEN }}
          lcov-file: ./coverage/lcov.info
          delete-old-comments: true

  # VBA Generator Specific Tests
  test-vba-generator:
    name: 🧪 VBA Generator Tests
    runs-on: ubuntu-latest
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 🔧 Setup Node.js
        uses: actions/setup-node@v4
        with:
          node-version: '20'
          cache: 'npm'

      - name: 📥 Install Dependencies
        run: npm ci

      - name: 🧪 Test VBA Generator Specifically
        run: npm test -- tests/generators/vbaEnglishGenerator.test.ts --verbose

      - name: 🧪 Test API Integration
        run: npm test -- tests/api/generator.test.ts --verbose

  # Code Quality Analysis
  code-quality:
    name: 📈 Code Quality Analysis
    runs-on: ubuntu-latest
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4
        with:
          fetch-depth: 0

      - name: 🔍 SonarCloud Scan
        uses: SonarSource/sonarcloud-github-action@master
        env:
          GITHUB_TOKEN: ${{ secrets.GITHUB_TOKEN }}
          SONAR_TOKEN: ${{ secrets.SONAR_TOKEN }}

  # Dependency Check
  dependency-review:
    name: 🔒 Dependency Review
    runs-on: ubuntu-latest
    
    steps:
      - name: 📦 Checkout Code
        uses: actions/checkout@v4

      - name: 🔍 Dependency Review
        uses: actions/dependency-review-action@v4
        with:
          fail-on-severity: moderate
          allow-licenses: MIT, Apache-2.0, BSD-2-Clause, BSD-3-Clause, ISC

  # Auto-assign reviewers and labels
  pr-automation:
    name: 🤖 PR Automation
    runs-on: ubuntu-latest
    
    steps:
      - name: 🏷️ Auto Label PR
        uses: actions/labeler@v5
        with:
          repo-token: ${{ secrets.GITHUB_TOKEN }}
          configuration-path: .github/labeler.yml

      - name: 👥 Auto Assign Reviewers
        uses: kentaro-m/auto-assign-action@v1.2.5
        with:
          configuration-path: .github/auto_assign.yml
```

---

## 🔑 Шаг 3: Добавьте GitHub Secrets

В Settings → Secrets and variables → Actions:

**Обязательные:**
- `CLOUDFLARE_API_TOKEN` - ваш Cloudflare API токен
- `CLOUDFLARE_ACCOUNT_ID` - ваш Cloudflare Account ID

**Опциональные:**
- `SNYK_TOKEN` - для security scanning  
- `SONAR_TOKEN` - для code quality analysis

---

## ✅ После добавления

Workflows автоматически начнут работать:
- ✅ **Push в main** → Автодеплой в production
- ✅ **Pull Request** → Все проверки качества  
- ✅ **Tests** → 34 автоматических теста

**Готово к использованию! 🚀**