# resumo-reunioes-teams

**Um Scrum Master que acompanha vários times passa o dia em reuniões e perde decisões, tarefas e pendências entre uma e outra. Esta skill do Claude Code transforma as transcrições do Microsoft Teams em resumos estruturados, salvos no OneDrive, que lembram o que ficou aberto de uma reunião para a outra.**

---

## O que ela faz

1. Busca as reuniões e as transcrições pelo conector Microsoft 365 (MCP) do Claude, ou aceita um arquivo `.vtt`/`.docx` exportado do Teams.
2. Identifica o **teor da reunião** (daily, diagnóstico, operacional, estratégico, alinhamento, review, planning, workshop) e estrutura o resumo de acordo com ele, sem template fixo.
3. Rastreia **contextos entre reuniões**: problemas abertos numa daily aparecem como pendentes nas seguintes e são marcados como resolvidos quando encerrados.
4. Resolve referências vagas ("aquele ticket", "o problema de ontem") procurando IDs do Jira e o contexto das reuniões anteriores do mesmo time.
5. Gera um documento `.docx` formatado e salva no OneDrive em `Reuniões dos Times/<time>/`.
6. Evita duplicidade: antes de processar, verifica se o resumo daquela reunião já existe.
7. Consolida a semana num relatório (JSON/HTML) que pode ser enviado por e-mail ou num canal do Teams, com script para agendamento semanal no Windows.

## Como obter as transcrições

**Caminho recomendado: o conector Microsoft 365 (MCP) do Claude.** Com o conector ligado na sua conta Microsoft 365, você não precisa baixar nada. A skill:

1. busca as reuniões no seu calendário do Outlook pelo conector;
2. lê o evento e pega o endereço da transcrição da reunião;
3. lê a transcrição pelo mesmo conector e segue para o resumo.

Limites que valem para esse caminho: a reunião precisa ter sido gravada com transcrição; reuniões em que você não é organizador podem não liberar a transcrição; dailys recorrentes costumam vir sem transcrição pela API.

**Alternativa: arquivo baixado.** Se a reunião não tiver transcrição disponível pelo conector, ou se você não tiver o conector, baixe a transcrição no Teams (`.vtt` ou `.docx`) e passe o caminho do arquivo. O script `scripts/parse_transcript.py` extrai o texto.

## Stack

Claude Code (skill em `SKILL.md`) · integração Microsoft 365 · Python 3.8+ (`msal`, `requests`, `python-docx`) · Microsoft Graph (OneDrive, e-mail e Teams) · PowerShell para o agendamento semanal

## Pré-requisitos

- [Claude Code](https://claude.ai/code) instalado
- Python 3.8 ou superior
- Integração **Microsoft 365** habilitada no Claude Code

> As dependências Python (`msal`, `requests`, `python-docx`) são instaladas automaticamente na primeira execução; não é preciso rodar `pip install`.

## Instalação

### 1. Clone o repositório na pasta de skills do Claude

**macOS / Linux:**
```bash
mkdir -p ~/.claude/skills
cd ~/.claude/skills
git clone https://github.com/sidneydiaraujo/resumo-reunioes-teams
```

**Windows (PowerShell):**
```powershell
New-Item -ItemType Directory -Force "$env:USERPROFILE\.claude\skills"
Set-Location "$env:USERPROFILE\.claude\skills"
git clone https://github.com/sidneydiaraujo/resumo-reunioes-teams
```

### 2. Habilite a integração Microsoft 365 no Claude Code

Nas configurações de integrações do Claude Code, habilite **Microsoft 365**. Na primeira vez, o Claude pede autenticação com a sua conta.

### 3. Reinicie o Claude Code

Feche e reabra o Claude Code para carregar a skill.

## Como usar

Peça ao Claude Code:

```
"Resume as reuniões de hoje"
"Faz o resumo da reunião de alinhamento do time"
"Processa essa transcrição: C:\Users\...\reuniao.vtt"
"Salva o resumo da reunião de ontem no OneDrive"
```

O Claude vai:
1. Buscar a reunião no seu calendário (ou processar o arquivo fornecido)
2. Verificar se já existe resumo salvo
3. Identificar o time, se não estiver claro
4. Gerar o `.docx` com o resumo estruturado conforme o teor da reunião
5. Salvar no OneDrive e devolver o link

## Filtros de reuniões

Na primeira execução, a skill pergunta como você quer filtrar as reuniões e salva a configuração em `skill_config.json` (arquivo local, não versionado). As opções incluem:

- **Anfitriões autorizados:** processar só reuniões criadas por pessoas específicas
- **Palavras-chave no título:** ignorar reuniões cujo título contenha certos termos, ou incluir grupos pelo prefixo do título
- **Times com rotina própria:** ignorar dailys, reviews e plannings de times que já têm o seu Scrum Master

Veja `skill_config.example.json` para a estrutura completa.

## Estrutura do projeto

```
resumo-reunioes-teams/
├── SKILL.md                        # Definição da skill (lida pelo Claude)
├── skill_config.example.json       # Modelo de configuração de filtros
└── scripts/
    ├── create_docx_smart.py        # Gera .docx no formato inteligente (padrão)
    ├── create_docx_diagnostico.py  # Gera .docx no formato diagnóstico
    ├── create_docx.py              # Gera .docx no formato legado
    ├── onedrive_upload.py          # Faz upload para o OneDrive
    ├── parse_transcript.py         # Processa arquivos .vtt e .docx locais
    ├── send_report.py              # Envia o relatório semanal consolidado
    ├── weekly_consolidate.py       # Consolida as reuniões da semana em JSON/HTML
    └── weekly_report_task.ps1      # Agendamento semanal automático
```

## Status

Em uso pelo autor. O repositório não tem versão numerada nem arquivo de licença; o histórico de mudanças está nos commits.

## O que este projeto mostra

- **Gestão ágil:** a rotina real de um Scrum Master com vários times (dailys, plannings, reviews, alinhamentos) virou um fluxo que guarda decisões e pendências sem depender da memória de ninguém.
- **IA aplicada:** a IA identifica o tipo da reunião, escolhe a estrutura do resumo e liga o que foi dito hoje ao que ficou aberto nas reuniões anteriores.
- **Automação:** integração com Microsoft 365 e Microsoft Graph, relatório semanal consolidado e agendamento no Windows.
- **Produto:** configuração guiada na primeira execução e filtros para cada contexto de time, sem editar código.
