# Script para inicializar repositório Git e fazer commit inicial

$repoUrl = "https://github.com/joaovictoramaralgoncalves/Or-amentos-Engenharia---Auditoria.git"

Write-Host "Inicializando repositório Git..." -ForegroundColor Green

# Inicializar repositório
git init

# Adicionar remote
git remote add origin $repoUrl

# Adicionar arquivos
Write-Host "Adicionando arquivos ao staging..." -ForegroundColor Green
git add .

# Verificar status
Write-Host "`nStatus do repositório:" -ForegroundColor Yellow
git status

# Fazer commit
Write-Host "`nFazendo commit inicial..." -ForegroundColor Green
git commit -m "Initial commit: Scripts de consolidação de planilhas de orçamentos

- Adicionado consolidar_planilhas_projetos.py com barra de progresso e timer
- Adicionado consolidar_bases_sinapi.py
- Adicionado consolidar_bases_sinapi_sintetico.py
- Adicionado consolidar_bases_goinfra.py
- Adicionado requirements.txt
- Adicionado .gitignore e README.md"

Write-Host "`nCommit realizado com sucesso!" -ForegroundColor Green
Write-Host "`nPara fazer push para o repositório remoto, execute:" -ForegroundColor Yellow
Write-Host "git push -u origin main" -ForegroundColor Cyan
Write-Host "ou" -ForegroundColor Yellow
Write-Host "git push -u origin master" -ForegroundColor Cyan
