# TorneioPro 2.0 - Sistema de Gestão de Torneios Escolares

Sistema completo para gerenciamento de torneios escolares com:
- **Autenticação**: login, registro, alteração de senha, reset de senha
- **Torneios**: CRUD completo, código de acesso para convidados
- **Modalidades/Categorias**: Futsal, Vôlei, Basquete, etc. (padrões + personalizadas)
- **Turmas/Séries**: Ensino Médio - 1ª/2ª/3ª Série com letras A/B/C (separados)
- **Equipes**: Cadastro com integrantes, limite configurável por categoria
- **Cabeças de Chave (Seeds)**: **Global** - máx. 4 para o campeonato inteiro, posições 1,2,3,4 com separação padrão
- **Chave Global**: **Uma única chave para todo o torneio** (todas as modalidades juntas), eliminação simples com BYEs
- **Placares**: Atualização por partida com avanço automático do vencedor
- **Ranking Global**: Auto-calculado (pts, V/E/D, GP/GC, SG) + edição manual
- **Auxiliares**: Adicionar usuários como ajudantes do torneio
- **Mural/Comunicados**: Publicações fixadas (comunicados) e normais, públicas ou internas
- **Acesso Público/Convidado**: Via código de acesso, sem login
- **Simulador de Campeonato**: Gera chave, simula placares aleatórios, calcula ranking
- **Reset de Inscrição**: Zera integrantes, stats e chaves de uma equipe

## Execução Rápida (Windows)

**Opção 1 - Tudo em um clique (recomendado):**
```
RODA_TUDO.bat
```
Este arquivo: apaga banco antigo → cria venv → instala deps → inicia servidor.

**Opção 2 - Manual:**
```cmd
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python app.py
```

**Opção 3 - Python direto (se já tem venv):**
```cmd
python run.py
```

Acesse: **http://localhost:5000**
- **Admin padrão**: `admin` / `admin123` — **ALTERE IMEDIATAMENTE!**

## Estrutura de Arquivos

```
TorneioPro2.0/
├── app.py              # Aplicação completa (models, routes, forms, logic)
├── run.py              # Launcher inteligente (detecta venv)
├── requirements.txt    # Dependências Python
├── .env.example        # Template de variáveis de ambiente
├── RODA_TUDO.bat       # Instalador + executor único (Windows)
├── build_exe.ps1       # Gerador de .exe standalone (PyInstaller)
├── templates/
│   ├── base.html       # Layout base + páginas auth + dashboard
│   ├── manage.html     # Gerenciamento do torneio (10 abas)
│   └── public_tournament.html  # Visualização pública/convidado
└── static/
    ├── style.css       # Estilos completos (CSS variables, responsivo)
    └── app.js          # JS: modais, AJAX membros, chaves, utilitários
```

## Novidades da Versão 2.0 (Refatorada)

| Antes | Agora |
|-------|-------|
| Turmas: nome + série combinados | **Série (1,2,3) + Letra (A,B,C) separados** |
| Seeds por categoria | **Seeds GLOBAIS** (máx 4 para o campeonato inteiro) |
| Chaves por categoria | **Chave GLOBAL única** (todas modalidades juntas) |
| Múltiplos arquivos Python | **app.py único** (~1200 linhas) |
| JS inline (erros VS Code) | **static/app.js** separado |
| SQLite path bug Windows | **Corrigido** (instance/ + as_posix()) |

## Modelo de Dados Principal

```
Tournament (1) ──< Category (modalidades)
Tournament (1) ──< SchoolClass (turmas: série + letra)
Category (1) ──< Team
SchoolClass (1) ──< Team
Team (1) ──< TeamMember
Tournament (1) ──< Seed (global, categoria=NULL, máx 4)
Tournament (1) ──< Match (global, categoria=NULL)
Tournament (1) ──< Ranking (global, categoria=NULL)
Tournament (1) ──< WallPost
User (N) ──< Tournament (owner + helpers)
```

## Fluxo Típico de Uso

1. **Login** como admin → **Criar Torneio** (nome, descrição, acesso público)
2. **Modalidades**: Adicionar padrões (Futsal, Vôlei...) ou criar personalizadas
3. **Turmas/Séries**: Adicionar padrões (1ª A, 1ª B, 2ª A...) ou criar customizadas
4. **Equipes**: Criar equipes escolhendo Modalidade + Série (1/2/3) + Letra (A/B/C)
5. **Integrantes**: Gerenciar membros de cada equipe (AJAX, sem reload)
6. **Seeds**: Definir até 4 cabeças de chave globais (posições 1,2,3,4)
7. **Chave Global**: Gerar bracket único para todo o torneio
8. **Placares**: Clicar nas partidas → inserir placar → confirmar → vencedor avança
9. **Ranking**: Auto-atualizado; pode editar manualmente se necessário
10. **Mural**: Publicar comunicados (fixados no topo) e avisos
11. **Convidados**: Compartilhar código de acesso → `/guest` → visualização pública
12. **Teste**: Aba "Teste Campeonato" → Simular → ver tudo funcionando

## Build Executável Standalone

```powershell
# Requer PyInstaller: pip install pyinstaller
.\build_exe.ps1
# Ou sem console (janela oculta):
.\build_exe.ps1 -NoConsole
```
Gera `dist/TorneioPro.exe` — roda em qualquer Windows sem Python instalado.

## Variáveis de Ambiente (.env)

```env
SECRET_KEY=sua-chave-secreta-forte
DATABASE_URL=sqlite:///instance/torneio.db
FLASK_DEBUG=False
```

## Solução de Problemas

| Erro | Solução |
|------|---------|
| `unable to open database file` | `RODA_TUDO.bat` recria pasta `instance/` e banco |
| `no such column: is_custom` | `RODA_TUDO.bat` apaga banco antigo e recria schema |
| `NOT NULL constraint: tournament_id` | EscolaClass agora aceita NULL (turmas globais) + FK corrigida |
| VS Code acusa erros JS | Todo JS movido para `static/app.js` |
| `AttributeError: helped_tournaments` | Corrigido com join explícito |
| `TypeError: manage_tournament() tournament_id` | Decorators usam `kw.pop('tournament_id')` |

## Licença

Uso educacional/interno. Modifique livremente.