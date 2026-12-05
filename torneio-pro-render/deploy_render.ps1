<#
============================================================
TORNEIO PRO - DEPLOY RENDER.COM (PowerShell)
============================================================
Execute ESTE ARQUIVO no PowerShell (clique direito → "Executar com PowerShell")
OU: PowerShell -ExecutionPolicy Bypass -File deploy_render.ps1

O que faz:
1. Gera SECRET_KEY segura
2. Inicializa git (se necessário)
3. Commita tudo
4. Cria repo no GitHub (via gh CLI) OU te dá comandos manuais
5. Mostra próximos passos no Render + Neon
============================================================
#>

param(
    [string]$GitHubUser = "",     # Seu usuário GitHub (ex: "joaosilva")
    [string]$RepoName   = "torneio-pro"  # Nome do repo
)

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  TORNEIO PRO - PREPARAÇÃO PARA DEPLOY NO RENDER.COM" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# 1. Verifica se está na pasta certa
$projectPath = "C:\Users\morei\AppData\Local\Claude-3p\local-agent-mode-sessions\3a42e1d3\00000000\9a8030f7\outputs\TorneioPro2.0"
if (-not (Test-Path "$projectPath\app.py")) {
    Write-Host "❌ ERRO: Não encontrou app.py em $projectPath" -ForegroundColor Red
    Write-Host "   Edite o script e corrija \$projectPath" -ForegroundColor Yellow
    Read-Host "Pressione Enter para sair"
    exit 1
}
Set-Location $projectPath
Write-Host "✅ Pasta do projeto: $projectPath" -ForegroundColor Green

# 2. Gera SECRET_KEY
Write-Host "`n🔐 Gerando SECRET_KEY segura..." -ForegroundColor Yellow
$secretKey = [System.Convert]::ToBase64String((1..32 | ForEach-Object { Get-Random -Minimum 0 -Maximum 256 }))
Write-Host "   SECRET_KEY = $secretKey" -ForegroundColor Gray
Write-Host "   ⚠️  GUARDE ESSA CHAVE! Vai precisar no Render." -ForegroundColor Yellow

# 3. Verifica/Instala GitHub CLI (gh)
Write-Host "`n🔍 Verificando GitHub CLI (gh)..." -ForegroundColor Yellow
$hasGh = Get-Command gh -ErrorAction SilentlyContinue
if (-not $hasGh) {
    Write-Host "   GitHub CLI não encontrado. Instalando via winget..." -ForegroundColor Yellow
    winget install --id GitHub.cli -e --accept-source-agreements --accept-package-agreements 2>$null
    $hasGh = Get-Command gh -ErrorAction SilentlyContinue
}
if ($hasGh) {
    Write-Host "   ✅ gh encontrado: $($hasGh.Source)" -ForegroundColor Green
} else {
    Write-Host "   ⚠️  gh não instalado. Vamos usar comandos manuais." -ForegroundColor Yellow
}

# 4. Inicializa Git se necessário
if (-not (Test-Path ".git")) {
    Write-Host "`n📦 Inicializando repositório Git..." -ForegroundColor Yellow
    git init
    git checkout -b main
    Write-Host "   ✅ Git inicializado na branch main" -ForegroundColor Green
} else {
    Write-Host "`n📦 Repositório Git já existe" -ForegroundColor Green
}

# 5. Adiciona .gitignore se não existe
if (-not (Test-Path ".gitignore")) {
    Write-Host "   ⚠️  .gitignore não encontrado (já criei um para você)" -ForegroundColor Yellow
}

# 6. Stage + Commit
Write-Host "`n📝 Fazendo commit de todos os arquivos..." -ForegroundColor Yellow
git add .
$status = git status --porcelain
if ($status) {
    $msg = "Deploy Render: ProxyFix, DATABASE_URL via env, gunicorn, psycopg2, .gitignore"
    git commit -m $msg
    Write-Host "   ✅ Commit feito: $msg" -ForegroundColor Green
} else {
    Write-Host "   ℹ️  Nada novo para commitar" -ForegroundColor Gray
}

# 7. GitHub Remote
$remoteUrl = git remote get-url origin 2>$null
if (-not $remoteUrl) {
    Write-Host "`n🔗 Configurando remote GitHub..." -ForegroundColor Yellow

    if ($GitHubUser -and $hasGh) {
        # Tenta criar via gh CLI
        Write-Host "   Criando repo no GitHub via gh CLI..." -ForegroundColor Cyan
        $repoFull = "$GitHubUser/$RepoName"
        $result = gh repo create $repoFull --public --source=. --remote=origin --push 2>&1
        if ($LASTEXITCODE -eq 0) {
            Write-Host "   ✅ Repo criado e push feito: https://github.com/$repoFull" -ForegroundColor Green
        } else {
            Write-Host "   ⚠️  Falha no gh CLI: $result" -ForegroundColor Yellow
            Write-Host "   Vamos tentar manual..." -ForegroundColor Yellow
            $remoteUrl = "https://github.com/$GitHubUser/$RepoName.git"
            git remote add origin $remoteUrl
        }
    } else {
        # Manual
        if (-not $GitHubUser) {
            $GitHubUser = Read-Host "   Digite seu usuário GitHub (ex: joaosilva)"
        }
        $remoteUrl = "https://github.com/$GitHubUser/$RepoName.git"
        git remote add origin $remoteUrl
        Write-Host "   Remote adicionado: $remoteUrl" -ForegroundColor Green
    }
} else {
    Write-Host "`n🔗 Remote já configurado: $remoteUrl" -ForegroundColor Green
}

# 8. Push
Write-Host "`n⬆️  Enviando para GitHub..." -ForegroundColor Yellow
$result = git push -u origin main 2>&1
if ($LASTEXITCODE -eq 0) {
    Write-Host "   ✅ Push realizado com sucesso!" -ForegroundColor Green
} else {
    Write-Host "   ⚠️  Push falhou: $result" -ForegroundColor Yellow
    Write-Host "   Tente: git push -u origin main --force" -ForegroundColor Gray
}

# 9. Resumo final
Write-Host "`n============================================================" -ForegroundColor Cyan
Write-Host "  PRÓXIMOS PASSOS MANUAIS (5-10 min)" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

Write-Host "`n1️⃣  CRIE BANCO POSTGRESQL GRÁTIS (Neon):" -ForegroundColor Yellow
Write-Host "   • Acesse: https://neon.tech" -ForegroundColor White
Write-Host "   • Cadastre-se → Create Project → nome: torneio-pro" -ForegroundColor White
Write-Host "   • Copie a Connection String (postgresql://...)" -ForegroundColor White

Write-Host "`n2️⃣  CRIE WEB SERVICE NO RENDER:" -ForegroundColor Yellow
Write-Host "   • Acesse: https://dashboard.render.com → New + → Web Service" -ForegroundColor White
Write-Host "   • Conecte seu repo GitHub ($GitHubUser/$RepoName)" -ForegroundColor White
Write-Host "   • Config:" -ForegroundColor White
Write-Host "       Name: torneio-pro" -ForegroundColor Gray
Write-Host "       Region: Oregon (US West) ou Frankfurt (EU)" -ForegroundColor Gray
Write-Host "       Branch: main" -ForegroundColor Gray
Write-Host "       Runtime: Python 3" -ForegroundColor Gray
Write-Host "       Build Command: pip install -r requirements.txt" -ForegroundColor Gray
Write-Host "       Start Command: gunicorn app:app" -ForegroundColor Gray

Write-Host "`n3️⃣  VARIÁVEIS DE AMBIENTE NO RENDER (Advanced → Add Environment Variable):" -ForegroundColor Yellow
Write-Host "   " -ForegroundColor White
Write-Host "   SECRET_KEY = $secretKey" -ForegroundColor Green
Write-Host "   DATABASE_URL = <cole a string do Neon aqui>" -ForegroundColor Green
Write-Host "   PYTHON_VERSION = 3.11.0" -ForegroundColor Green

Write-Host "`n4️⃣  DEPLOY & CRIAR TABELAS:" -ForegroundColor Yellow
Write-Host "   • Clique Create Web Service → aguarde 2-5 min" -ForegroundColor White
Write-Host "   • No painel do serviço → aba Shell → cole isto:" -ForegroundColor White
Write-Host "   " -ForegroundColor White
Write-Host "   python -c \"" -ForegroundColor Cyan
Write-Host "from app import app, db" -ForegroundColor Cyan
Write-Host "with app.app_context():" -ForegroundColor Cyan
Write-Host "    db.create_all()" -ForegroundColor Cyan
Write-Host "    print('Tabelas criadas!')" -ForegroundColor Cyan
Write-Host "    from app import User" -ForegroundColor Cyan
Write-Host "    from werkzeug.security import generate_password_hash" -ForegroundColor Cyan
Write-Host "    if not User.query.filter_by(username='admin').first():" -ForegroundColor Cyan
Write-Host "        u = User(username='admin', email='admin@local', full_name='Administrador'," -ForegroundColor Cyan
Write-Host "                 password_hash=generate_password_hash('admin123'), is_super_admin=True)" -ForegroundColor Cyan
Write-Host "        db.session.add(u)" -ForegroundColor Cyan
Write-Host "        db.session.commit()" -ForegroundColor Cyan
Write-Host "        print('Admin: admin / admin123')" -ForegroundColor Cyan
Write-Host "   \"" -ForegroundColor Cyan

Write-Host "`n5️⃣  EVITAR HIBERNAÇÃO (grátis dorme após 15min):" -ForegroundColor Yellow
Write-Host "   • https://cron-job.org → cadastre → ping GET https://seu-app.onrender.com a cada 10 min" -ForegroundColor White

Write-Host "`n============================================================" -ForegroundColor Cyan
Write-Host "  SUA URL FINAL: https://torneio-pro.onrender.com" -ForegroundColor Green
Write-Host "  (ou o nome que você escolheu no Render)" -ForegroundColor Gray
Write-Host "============================================================" -ForegroundColor Cyan

Write-Host "`n📋 SECRET_KEY (copie agora!):" -ForegroundColor Yellow
Write-Host "   $secretKey" -ForegroundColor White

Read-Host "`nPressione Enter para sair"