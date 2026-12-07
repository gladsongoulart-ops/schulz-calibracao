# Documentação Final do MVP e Manual do Usuário

**Projeto Aplicado I — AV 04 (Finalização do MVP e Geração do Executável)**  
**Empresa parceira:** Schulz S.A. — Laboratório de Metrologia  
**Sistema:** Schulz Calibração — Ingestão Automatizada de Planilhas e Emissão de Certificados

**Equipe:** Gladson Goulart, Carla Tayna, Marx Braga Camilo  
**Docentes:** Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina  
**Data de entrega:** 30/11/2026

---

## Sumário

1. [Visão Geral do Projeto](#1-visão-geral-do-projeto)
2. [Arquitetura Final Integrada](#2-arquitetura-final-integrada)
3. [Estrutura de Arquivos](#3-estrutura-de-arquivos)
4. [Guia de Geração do Executável (Build)](#4-guia-de-geração-do-executável-build)
5. [Manual do Usuário](#5-manual-do-usuário)
6. [Plano de Testes Realizados](#6-plano-de-testes-realizados)
7. [Resultados Obtidos](#7-resultados-obtidos)
8. [Conclusões](#8-conclusões)
9. [Anexos](#9-anexos)

---

## 1. Visão Geral do Projeto

### 1.1 Contexto

O laboratório de metrologia da Schulz S.A. registrava os ensaios de calibração de dispositivos de controle em planilhas Excel preenchidas manualmente. O processo apresentava três gargalos:

- **Inconsistência de nomenclatura:** acentos, espaços e caracteres inválidos nos parâmetros, impedindo qualquer análise automatizada.
- **Cálculo manual de status:** o técnico comparava cada medição com a tolerância à mão, gerando erros de julgamento.
- **Ausência de histórico consultável:** cada ensaio ficava isolado na sua planilha, sem rastreabilidade por instrumento.

### 1.2 Solução entregue

O sistema **Schulz Calibração** automatiza o ciclo completo:

1. **Ingestão e saneamento** — lê a planilha de registro do ensaio, normaliza os dados segundo as regras da AV01 e grava no banco SQLite.
2. **Motor de classificação** — calcula média, desvio padrão e erro de cada parâmetro, classificando cada um como APROVADO ou REPROVADO.
3. **Emissão de certificado** — consulta relacional com JOIN, consolida o status do dispositivo e gera o certificado em texto e os resultados em CSV.
4. **Interface gráfica e executável** — o técnico opera tudo por uma janela simples (`Schulz_Calibracao.exe`), sem terminal nem IDE.

### 1.3 Resultado operacional

| Indicador | Antes | Depois |
|---|---|---|
| Tempo de emissão do certificado | ~40 min (manual) | < 5 s (automático) |
| Erros de cálculo de status | Frequentes | Zero (regra determinística) |
| Rastreabilidade por instrumento | Inexistente | Histórico completo no SQLite |
| Padronização de nomenclatura | Manual | Automática (24 correções no ensaio real) |

---

## 2. Arquitetura Final Integrada

### 2.1 Diagrama de fluxo ponta a ponta

```text
┌─────────────────────────────────────────────────────────────────────────┐
│                         ENTRADA — PLANILHA EXCEL                        │
│                    Registro MMC.xlsx (aba "Registro")                   │
│  Linhas 1-12 : cabeçalho (técnico, equipamento, padrão, procedimento)   │
│  Linha 13    : cabeçalho da tabela (Characteristic, Nominal, Tol, ...)  │
│  Linhas 14-27: 14 parâmetros do ensaio                                  │
└────────────────────────────────────┬────────────────────────────────────┘
                                     │
                                     ▼
┌─────────────────────────────────────────────────────────────────────────┐
│                  INTERFACE DO TÉCNICO (Tkinter / CLI)                   │
│  Botão "Procurar..." → escolhe a planilha                               │
│  Botão "Processar e emitir certificado" → dispara o fluxo abaixo        │
└────────────────────────────────────┬────────────────────────────────────┘
                                     │
                                     ▼
┌─────────────────────────────────────────────────────────────────────────┐
│              MÓDULO 1 — INGESTÃO E SANEAMENTO (ETL)                     │
│                     07_gerador_certificado.py                           │
│                                                                         │
│  Leitor openpyxl  →  Motor de saneamento  →  Validação de domínio       │
│  (read_only)                                 (04_classes.py)            │
│                                                                         │
│  Regras aplicadas:                                                      │
│   • Acentuação normalizada       → 24 ocorrências no ensaio real        │
│   • Tolerância normalizada (abs) → 6 ocorrências no ensaio real         │
│   • Placeholders → None          → "---", "N/A", "00/00/0000"           │
│   • Vírgula decimal → ponto      → "6,0787295" → 6.0787295              │
│   • Data BR → ISO                → "26/08/2026" → "2026-08-26"          │
└────────────────────────────────────┬────────────────────────────────────┘
                                     │
                                     ▼
┌─────────────────────────────────────────────────────────────────────────┐
│                    MÓDULO 2 — PERSISTÊNCIA (SQLite)                     │
│                          schulz_calibracao.db                           │
│                                                                         │
│   tecnico ◄──── certificado ────► equipamento                           │
│                      │                                                  │
│                      ▼                                                  │
│                   medicao  (N medições por certificado)                 │
│                                                                         │
│   PRAGMA foreign_keys = ON  (integridade referencial ativa)             │
└────────────────────────────────────┬────────────────────────────────────┘
                                     │
                                     ▼
┌─────────────────────────────────────────────────────────────────────────┐
│              MÓDULO 3 — MOTOR DE EMISSÃO DE CERTIFICADOS                │
│                                                                         │
│  CertificadoDAO.certificado_completo(id)                                │
│    SELECT ... FROM certificado c                                        │
│      INNER JOIN equipamento e ON e.id_equipamento = c.id_equipamento    │
│      INNER JOIN tecnico     t ON t.id_tecnico     = c.id_tecnico        │
│      LEFT  JOIN tecnico     s ON s.id_tecnico     = c.id_solicitante    │
│    WHERE c.id_certificado = ?                                           │
│                                                                         │
│  Consolidação:                                                          │
│    APROVADO  se TODOS os parâmetros estiverem APROVADOS                 │
│    REPROVADO se QUALQUER parâmetro estiver REPROVADO                    │
└────────────────────────────────────┬────────────────────────────────────┘
                                     │
                                     ▼
┌─────────────────────────────────────────────────────────────────────────┐
│                          SAÍDA — ARTEFATOS                              │
│   certificados/certificado_<numero>.pdf   (certificado oficial, A4)     │
│   certificados/certificado_<numero>.txt   (versão texto)                │
│   certificados/resultados_<numero>.csv    (tabela de resultados)        │
│   Janela: "STATUS DO DISPOSITIVO: REPROVADO"                            │
└─────────────────────────────────────────────────────────────────────────┘
```

### 2.2 Camadas do sistema

| Camada | Arquivo | Responsabilidade |
|---|---|---|
| Apresentação | `07_gerador_certificado.py` | Interface gráfica (Tkinter), modo CLI, orquestração |
| Ingestão | `07_gerador_certificado.py` | Leitura da planilha e saneamento |
| Domínio | `04_classes.py` | Entidades, validação, regras metrológicas |
| Persistência | `04_classes.py` (DAOs) | Acesso ao SQLite, mapeamento objeto-relacional |
| Esquema | `03_banco.sql` | DDL, chaves estrangeiras, índices |
| Demonstração | `05_main.py` | Prova das 11 operações CRUD + JOIN (AV03) |
| Build | `build.bat` | Empacotamento com PyInstaller |
| Evidência | `evidencia_build.py` | Relatório de build e testes |

### 2.3 Decisões de projeto

**Por que SQLite e não um servidor de banco?**
O técnico da Schulz opera em estações Windows sem infraestrutura de TI dedicada. O SQLite é um arquivo único, não exige instalação e mantém a integridade referencial com `PRAGMA foreign_keys = ON`.

**Por que separar `certificado` de `medicao`?**
Um ensaio de calibração tem um cabeçalho (número, data, técnico, padrão utilizado) e N parâmetros avaliados. Modelar o cabeçalho separadamente permite que o status consolidado seja derivado das medições filhas, sem duplicar dados.

**Por que o status é calculado e não informado?**
A classe `Medicao` recebe apenas as leituras brutas (`medida1`, `medida2`) e o `Certificado` recebe apenas os `status` das filhas. Nenhum dos dois aceita o resultado pronto — isso elimina a possibilidade de um status inconsistente entrar no banco.

**Por que `tol_menos` é sempre absoluto?**
A planilha da Schulz traz a tolerância inferior como valor negativo (`-0,05`) em algumas linhas e positivo (`0,05`) em outras. Normalizar para absoluto no construtor elimina a ambiguidade e garante que `limite_inferior = nominal - tol_menos` funcione sempre.

**Por que Tkinter na interface?**
Faz parte da biblioteca padrão do Python, não adiciona dependências e é empacotado pelo PyInstaller sem configuração extra.

---

## 3. Estrutura de Arquivos

### 3.1 Árvore do projeto

O repositório é organizado em uma pasta por entrega (`AV01/` a `AV04/`). A pasta `AV04/` é autocontida e reúne tudo o que o MVP final precisa:

```text
AV04/
├── 03_banco.sql                  # DDL: 4 tabelas, índices, FKs (origem: AV02)
├── 04_classes.py                 # Domínio + DAOs (origem: AV03)
├── 07_gerador_certificado.py     # ETL + certificado + interface
├── 08_mvp_final_manual.md        # Este documento
├── build.bat                     # Script de build (Windows)
├── evidencia_build.py            # Gerador da evidência de build
├── evidencia_build.txt           # Evidência gerada
├── Registro MMC.xlsx             # Planilha de entrada (ensaio real)
├── schulz_calibracao.db          # Banco SQLite (gerado em runtime)
├── docs/img/                     # Capturas de tela deste manual
├── certificados/                 # Artefatos gerados
│   ├── certificado_<numero>.pdf
│   ├── certificado_<numero>.txt
│   └── resultados_<numero>.csv
└── dist/
    └── Schulz_Calibracao.exe     # Executável gerado pelo PyInstaller
```

### 3.2 Dependências

| Dependência | Versão mínima | Uso |
|---|---|---|
| Python | 3.10 | Type hints `X \| None` |
| openpyxl | 3.1 | Leitura das planilhas `.xlsx` |
| PyInstaller | 6.0 | Empacotamento do executável |
| tkinter | stdlib | Interface gráfica |
| sqlite3 | stdlib | Persistência |
| statistics | stdlib | `stdev` (desvio padrão amostral) |
| decimal | stdlib | Comparações sem ruído binário |

As dependências de terceiros são instaladas pelo `build.bat`. O usuário final do executável não precisa instalar nada.

---

## 4. Guia de Geração do Executável (Build)

### 4.1 Pré-requisitos

- Windows 10 ou 11
- Python 3.10 ou superior instalado com **"Add Python to PATH"** marcado
- Acesso à internet para o `pip install`

### 4.2 Build no Windows

Abra o Prompt de Comando na pasta do projeto e rode:

```bat
cd "C:\caminho\do\repositorio\AV04"
build.bat
```

O script verifica se o Python está no PATH e executa cinco etapas:

```text
[1/5] Criando ambiente virtual...        (.venv)
[2/5] Instalando dependencias...         (openpyxl, pyinstaller)
[3/5] Limpando builds anteriores...      (build/, dist/, *.spec)
[4/5] Compilando executavel...           (PyInstaller)
[5/5] Montando pasta de distribuicao...  (dist\Schulz_Calibracao\)

============================================
 BUILD CONCLUIDO
============================================
 Executavel : dist\Schulz_Calibracao.exe
 Pacote     : dist\Schulz_Calibracao\
```

### 4.3 O comando PyInstaller

Comando executado pelo `build.bat`:

```bat
pyinstaller ^
    --onefile ^
    --windowed ^
    --name Schulz_Calibracao ^
    --add-data "03_banco.sql;." ^
    --add-data "04_classes.py;." ^
    --hidden-import openpyxl ^
    --hidden-import openpyxl.cell._writer ^
    --collect-submodules openpyxl ^
    --clean ^
    --noconfirm ^
    07_gerador_certificado.py
```

Pontos críticos:

- `--onefile` gera um único `.exe`, fácil de copiar para a estação do técnico.
- `--windowed` abre direto a janela da interface, sem console preto.
- `--add-data` empacota o DDL e o módulo de classes. Sem isso, o executável não os encontra na pasta temporária. No Windows o separador é `;`.
- `--hidden-import` e `--collect-submodules` garantem que o openpyxl seja incluído inteiro, já que o PyInstaller não detecta imports dinâmicos.

### 4.4 Evidência de build

```bash
python evidencia_build.py
```

Gera o `evidencia_build.txt` com cinco seções: dependências instaladas, arquivos de origem, autoteste do `.py`, validação do executável e processamento da planilha real. Esse arquivo é a prova de que o build funciona.

### 4.5 Distribuição

Para entregar ao técnico da Schulz, basta copiar dois itens para a mesma pasta:

```text
Schulz_Calibracao.exe
Registro MMC.xlsx
```

O executável cria o banco e a pasta `certificados/` na primeira execução, ao lado de si mesmo.

---

## 5. Manual do Usuário

### 5.1 Para quem é este manual

Técnico de metrologia da Schulz S.A. que precisa calibrar um dispositivo de controle e emitir o certificado. Não é necessário saber programar.

### 5.2 Primeira execução

1. Copie o `Schulz_Calibracao.exe` para uma pasta de trabalho (por exemplo, `C:\Metrologia\`).
2. Copie a planilha de ensaio para a mesma pasta.
3. Dê duplo clique no executável.

Na primeira execução, o programa cria:

- `schulz_calibracao.db` — o banco de dados
- `certificados/` — a pasta onde os certificados serão salvos

### 5.3 Passo a passo na interface

**Passo 1 — Abrir o programa.** Ao dar duplo clique, abre a janela *Schulz Calibração — Gerador de Certificados*:

![Tela inicial do Schulz Calibração](docs/img/01_tela_inicial.png)

```text
┌──────────────────────────────────────────────────────────────┐
│ Schulz Calibração — Gerador de Certificados            _ □ X │
├──────────────────────────────────────────────────────────────┤
│            Gerador de Certificados de Calibração             │
│                                                              │
│  Planilha de entrada:                                        │
│  [ C:\Metrologia\Registro MMC.xlsx          ] [Procurar...]  │
│  [ ] Recriar banco (apaga o histórico)                       │
│ ┌──────────────────────────────────────────────────────────┐ │
│ │ (área de resultado)                                      │ │
│ └──────────────────────────────────────────────────────────┘ │
│ [          Processar e emitir certificado                  ] │
└──────────────────────────────────────────────────────────────┘
```

**Passo 2 — Escolher a planilha.** Clique em **Procurar...** e selecione o arquivo `.xlsx` do ensaio:

![Seleção da planilha](docs/img/02_selecionar_planilha.png)

**Passo 3 — Processar.** Clique em **Processar e emitir certificado**. Deixe *Recriar banco* desmarcado para manter o histórico.

**Passo 4 — Ler o resultado.** Uma mensagem confirma o número do certificado e o status. A área de resultado mostra o **STATUS DO DISPOSITIVO** e o certificado completo:

![Resultado do processamento](docs/img/03_resultado.png)

**Passo 5 — Abrir o certificado.** Clique em **Abrir certificado em PDF** para ver o documento no leitor de PDF. Os arquivos ficam na pasta `certificados/` ao lado do executável: o `.pdf` para imprimir ou enviar, o `.txt` como versão texto e o `.csv` para abrir no Excel:

![Pasta de certificados](docs/img/04_pasta_certificados.png)

### 5.4 Modo linha de comando (para a equipe técnica)

Para uso em lote, automação ou testes, rode o script Python:

```bash
python 07_gerador_certificado.py --cli --planilha "Registro MMC.xlsx"
```

| Argumento | Função |
|---|---|
| `--cli` | Roda no terminal, sem a janela |
| `--planilha NOME` | Define a planilha de entrada |
| `--db CAMINHO` | Usa outro arquivo de banco SQLite |
| `--recriar` | Apaga o banco antes de processar |
| `--selftest` | Roda os 12 casos de teste internos |

> O executável é gerado em modo janela (`--windowed`), sem console. Os argumentos funcionam nele também, mas as mensagens de texto só aparecem quando o comando é rodado pelo script Python.

### 5.5 Lendo o certificado

O programa gera três arquivos na pasta `certificados/`:

**`certificado_<numero>.pdf`** — o certificado oficial em A4, pronto para imprimir ou enviar ao cliente. O status aparece em destaque (verde para APROVADO, vermelho para REPROVADO), cada parâmetro tem o status colorido na tabela e há campos de assinatura. O PDF é gerado pelo próprio programa, sem bibliotecas extras. Contém:

1. Descrição do instrumento calibrado
2. Padrão utilizado
3. Procedimento de calibração
4. Responsáveis
5. Tabela de resultados (14 parâmetros)
6. Resultado final (APROVADO / REPROVADO)
7. Observações sobre a incerteza expandida

**`certificado_<numero>.txt`** — o mesmo conteúdo em texto simples, exibido na janela do programa.

**`resultados_<numero>.csv`** — os dados brutos em formato de planilha, para conferência ou importação em outro sistema.

### 5.6 Interpretando o resultado

| Status | Significado | Ação |
|---|---|---|
| APROVADO | Todos os parâmetros dentro da tolerância | Dispositivo liberado para uso |
| REPROVADO | Um ou mais parâmetros fora da tolerância | Dispositivo bloqueado; avaliar ajuste ou descarte |

No certificado, cada parâmetro mostra nominal, tolerância, valor obtido, erro e status individual. O técnico identifica rapidamente qual parâmetro reprovou.

### 5.7 Mensagens de erro comuns

| Mensagem | Causa | Solução |
|---|---|---|
| "Selecione uma planilha primeiro." | Botão de processar clicado sem planilha | Clique em **Procurar...** e escolha o arquivo |
| Arquivo não encontrado | Caminho da planilha inválido | Selecione a planilha novamente |
| Cabeçalho da tabela não encontrado | Planilha sem a tabela de medição | Confira se é a planilha de ensaio correta |
| Nenhum parâmetro válido | Todos os dados são placeholders | Preencha a planilha antes de rodar |
| FOREIGN KEY constraint failed | Tentativa de excluir registro com dependências | Exclua as medições antes do certificado |

### 5.8 Boas práticas

- Faça backup do `schulz_calibracao.db` antes de usar **Recriar banco** ou `--recriar`.
- Use nomes de planilha descritivos (`Registro_MMC_2026-11.xlsx`).
- Confira o cabeçalho da planilha antes de rodar: técnico, equipamento, padrão e procedimento preenchidos geram um certificado completo.
- Guarde os certificados emitidos: eles são o registro formal do ensaio.

---

## 6. Plano de Testes Realizados

### 6.1 Casos de teste automatizados (autoteste)

O comando `python 07_gerador_certificado.py --selftest` executa 12 casos que cobrem saneamento, classificação e consolidação.

| ID | Caso | Entrada | Saída esperada | Resultado |
|---|---|---|---|---|
| CT01 | Acento removido | `62P_DIÂMETRO 1` | `62P_DIAMETRO 1` | OK |
| CT02 | Placeholder vira vazio | `---` | `None` | OK |
| CT03 | Vírgula decimal | `6,0787295` | `6.0787295` | OK |
| CT04 | tol_menos absoluto | `-0,01` | `0.01` | OK |
| CT05 | Data BR → ISO | `26/08/2026` | `2026-08-26` | OK |
| CT06 | Data placeholder rejeitada | `00/00/0000` | `None` | OK |
| CT07 | Limite superior exato | média 50,05; tol 0,05 | APROVADO | OK |
| CT08 | Acima do limite | média 50,06; tol 0,05 | REPROVADO | OK |
| CT09 | Consolidado com 1 reprovado | [APROV, REPROV] | REPROVADO | OK |
| CT10 | Consolidado todos aprovados | [APROV, APROV] | APROVADO | OK |
| CT11 | Consolidar vazio | [] | Erro levantado | OK |
| CT12 | Medida vazia bloqueada | `medida2 = " "` | Erro de validação | OK |

**Resultado:** 12 casos, 0 falhas.

### 6.2 Casos de teste do núcleo (05_main.py)

| Etapa | O que testa | Resultado esperado |
|---|---|---|
| [1] | Recriação do banco a partir do DDL | Banco criado |
| [2] | INSERT de técnicos e equipamentos | 4 registros |
| [3] | Criação do certificado | id=1, status provisório |
| [4] | INSERT de medições com classificação | 3 medições |
| [5] | Bloqueio de medição incompleta (RN01) | Erro de validação |
| [6] | Rejeição de FK inexistente | Erro de persistência |
| [7] | UPDATE com recálculo | Status muda |
| [8] | JOIN triplo | Relatório completo |
| [9] | Consolidação do certificado | Status consolidado |
| [10] | Histórico por equipamento | Lista de medições |
| [11] | DELETE com proteção de FK | Bloqueio correto |

### 6.3 Teste com a planilha real

**Entrada:** `Registro MMC.xlsx` (14 parâmetros do dispositivo de controle)

**Saneamento aplicado:**

- 24 ocorrências de acentuação normalizadas
- 6 ocorrências de tolerância convertidas para absoluto

**Resultado:**

| Parâmetro | Nominal | Tol + | Obtido | Erro | Status |
|---|---:|---:|---:|---:|---|
| PLANICIDADE_REF | 0,0000 | 0,0500 | 0,002217 | +0,002217 | APROVADO |
| ENTRE CENTROS_REF | 0,0000 | 0,0400 | 0,027415 | +0,027415 | APROVADO |
| 62P_DIAMETRO 1 | 6,0750 | 0,0100 | 6,078729 | +0,003729 | APROVADO |
| 62P_POSICAO 1 | 0,0000 | 0,1000 | 0,429552 | +0,429552 | REPROVADO |
| 62P_DIAMETRO 2 | 6,0750 | 0,0100 | 6,078081 | +0,003081 | APROVADO |
| 62P_POSICAO 2 | 0,0000 | 0,1000 | 0,244611 | +0,244611 | REPROVADO |
| 13P_DIAMETRO 1 | 16,9640 | 0,0100 | 16,968448 | +0,004448 | APROVADO |
| 13P_POSICAO 1 | 0,0000 | 0,1000 | 0,959044 | +0,959044 | REPROVADO |
| 13P_DIAMETRO 2 | 16,9640 | 0,0100 | 16,969826 | +0,005826 | APROVADO |
| 13P_POSICAO 2 | 0,0000 | 0,1000 | 0,235575 | +0,235575 | REPROVADO |
| 106P_DIAMETRO 1 | 6,3450 | 0,0100 | 6,346313 | +0,001314 | APROVADO |
| 106P_POSICAO 1 | 0,0000 | 0,1000 | 0,132190 | +0,132190 | REPROVADO |
| 106P_DIAMETRO 2 | 6,3450 | 0,0100 | 6,348562 | +0,003562 | APROVADO |
| 106P_POSICAO 2 | 0,0000 | 0,1000 | 0,867758 | +0,867758 | REPROVADO |

**Consolidação:** 14 parâmetros, 8 aprovados, 6 reprovados → **REPROVADO**

**Análise:** todos os diâmetros passaram (erro máximo de 0,006 mm contra tolerância de 0,010 mm). Todas as posições reprovaram — a maior é a 13P_POSICAO 1 com 0,959 mm, quase 10× o limite de 0,1 mm. Isso indica desalinhamento geométrico do dispositivo, não erro de medição.

### 6.4 Teste do executável

| Teste | Como | Resultado |
|---|---|---|
| Abertura | Duplo clique em `Schulz_Calibracao.exe` | Janela aberta sem erro de dependência |
| Processamento | Selecionar `Registro MMC.xlsx` e clicar em **Processar** | Certificado emitido — REPROVADO |
| Persistência | Verificar `schulz_calibracao.db` ao lado do `.exe` | Banco criado |
| Saídas | Verificar `certificados/` | 3 arquivos (`.pdf`, `.txt` e `.csv`) |
| Autoteste | `Schulz_Calibracao.exe --selftest` (via `evidencia_build.py`) | Código de saída 0 |

---

## 7. Resultados Obtidos

### 7.1 Objetivos alcançados

| Objetivo | Status | Evidência |
|---|---|---|
| Ingestão automatizada de planilhas | Alcançado | 14 parâmetros lidos e saneados |
| Aplicação das regras de higienização | Alcançado | 24 acentos + 6 tolerâncias corrigidos |
| Gravação segura no SQLite | Alcançado | Certificado id=1 com 14 medições |
| Consulta relacional (JOIN) | Alcançado | Equipamento, técnico e medições recuperados em uma consulta |
| Emissão de certificado | Alcançado | `.pdf`, `.txt` e `.csv` gerados |
| Consolidação de status | Alcançado | REPROVADO (8 de 14 aprovados) |
| Interface para o técnico | Alcançado | Janela Tkinter com seleção de planilha |
| Executável sem dependências | Alcançado | `Schulz_Calibracao.exe` funcional |

### 7.2 Ganhos operacionais

- **Redução de erro de cálculo.** Média, desvio e classificação são calculados pela classe, nunca à mão. O técnico não precisa mais conferir fórmula.
- **Rastreabilidade completa.** Cada certificado vincula equipamento, técnico executante, solicitante, data e os 14 parâmetros. O histórico fica no banco e pode ser consultado por equipamento.
- **Padronização de nomenclatura.** A normalização de acentos e espaços garante que DIÂMETRO e DIAMETRO sejam o mesmo parâmetro em qualquer planilha.
- **Eliminação de dependência de IDE.** O técnico abre o `.exe` com duplo clique e opera por botões. Não precisa de Python, VS Code ou terminal.

---

## 8. Conclusões

### 8.1 O que funcionou bem

A separação em camadas provou seu valor durante o desenvolvimento. Quando o DDL mudou para incluir a tabela `certificado`, apenas o `04_classes.py` e o `03_banco.sql` precisaram de ajuste — o `05_main.py` e o `07` continuaram funcionando com pequenas adaptações.

O cálculo no domínio, com `Decimal` em vez de `float`, eliminou os erros de arredondamento que apareciam nos testes iniciais. Uma média de 50,05 com tolerância 0,05 agora é classificada corretamente como APROVADO, sem depender de comparação de ponto flutuante.

O fallback seguro para dados ausentes evitou que planilhas incompletas quebrassem o fluxo. O certificado sai com NAO INFORMADO no técnico, mas o ensaio é registrado e pode ser corrigido depois.

### 8.2 Limitações conhecidas

- **Cabeçalho da planilha incompleto.** A `Registro MMC.xlsx` não traz técnico, código do equipamento, padrão nem procedimento preenchidos. O certificado emitido mostra esses campos como "não informado". A solução definitiva é preencher o cabeçalho na planilha ou permitir informar esses dados na interface.
- **Sem assinatura digital.** O certificado é emitido em PDF, mas sem assinatura criptográfica nem hash de integridade. Para uso formal, seria necessário assinar o PDF com certificado digital (ICP-Brasil).
- **Sem cálculo de incerteza combinada.** O certificado declara a incerteza expandida e o fator k, mas não calcula a incerteza combinada a partir das fontes (repetitividade, resolução, padrão).

### 8.3 Trabalhos futuros

- Campos na interface para informar técnico, equipamento e padrão quando a planilha vier incompleta.
- Exportação em PDF com assinatura digital.
- Cálculo completo da incerteza de medição conforme EA-4/02.
- Dashboard de acompanhamento com taxa de aprovação por equipamento.
- Integração com o sistema de manutenção da Schulz via API.

---

## 9. Anexos

### 9.1 Comandos de referência

```bash
# Demonstração do núcleo (11 etapas) — pasta AV03/
cd AV03
python 05_main.py

# Comandos abaixo — pasta AV04/
cd ../AV04

# Autoteste do gerador
python 07_gerador_certificado.py --selftest

# Abrir a interface gráfica
python 07_gerador_certificado.py

# Processar planilha real pelo terminal
python 07_gerador_certificado.py --cli --planilha "Registro MMC.xlsx"

# Gerar executável (Windows)
build.bat

# Gerar evidência de build
python evidencia_build.py
```

### 9.2 Consultas úteis no banco

```sql
-- Consultar todos os certificados
SELECT numero, data_calibracao, status FROM certificado;

-- Consultar medições de um certificado
SELECT parametro, media, status
FROM medicao
WHERE id_certificado = 1
ORDER BY id_medicao;

-- Resumo por equipamento
SELECT e.codigo, e.denominacao,
       COUNT(c.id_certificado) AS total,
       SUM(CASE WHEN c.status = 'APROVADO' THEN 1 ELSE 0 END) AS aprovados
FROM equipamento e
LEFT JOIN certificado c ON c.id_equipamento = e.id_equipamento
GROUP BY e.id_equipamento;
```

### 9.3 Glossário

| Termo | Definição |
|---|---|
| Calibração | Conjunto de operações que estabelece a relação entre os valores indicados por um instrumento e os valores de referência |
| Certificado | Documento que registra o resultado de uma calibração |
| Incerteza expandida (U) | Incerteza de medição multiplicada pelo fator de abrangência k |
| Fator k | Multiplicador que define o nível de confiança da incerteza (k=2 ≈ 95%) |
| Tolerância | Faixa admissível de variação em torno do valor nominal |
| Valor nominal | Valor de referência especificado para o parâmetro |
| Desvio padrão | Medida da dispersão entre as medições repetidas |
| EA-4/02 | Documento de referência europeu para expressão da incerteza em calibração |

---

*Projeto Aplicado I — AV04 | Schulz S.A. | Novembro de 2026*
