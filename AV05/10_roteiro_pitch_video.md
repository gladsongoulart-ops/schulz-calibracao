# 10 — Roteiro de Narração e Ficha de Entrega

**Projeto Aplicado I — AV 05 (Pitch Técnico-Comercial e Demonstração em Vídeo)**  
**Empresa parceira:** Schulz S.A. — Laboratório de Metrologia  
**Solução:** Schulz Calibração — Emissão Automatizada de Certificados de Calibração  
**Equipe:** Gladson Goulart, Carla Tayna, Marx Braga Camilo  
**Docentes:** Prof. MSc. Hugo Menezes Barra e Prof. Rodrigo Losina

---

## 1. Ficha de entrega

| Item | Link / arquivo |
|---|---|
| Vídeo demonstrativo (YouTube, **Não Listado**) | [https://youtu.be/5ITw4RfKaLI](https://youtu.be/5ITw4RfKaLI) |
| Repositório GitHub final (AV01 a AV05) | https://github.com/gladsongoulart-ops/schulz-calibracao |
| Slides do pitch | `09_pitch_schulz.pdf` e `09_pitch_schulz.pptx` |
| Evidências dos testes | `evidencias/` (certificados APROVADO e REPROVADO, consultas SQLite) |

**Validação do link:** o vídeo foi aberto em janela anônima do navegador, sem login, antes da entrega. ☑ conferido

---

## 2. Divisão de papéis

| Integrante | Papel no pitch | Slides | Parte do vídeo |
|---|---|---|---|
| **Gladson Goulart** | Abertura, arquitetura técnica e encerramento | 01, 06, 07, 11 | Abertura, estrutura do repositório, encerramento |
| **Carla Tayna** | Problema de negócio e ganhos operacionais (ROI) | 02, 03, 10 | Problema da Schulz e ganhos |
| **Marx Braga Camilo** | Solução, proposta de valor e demonstração ao vivo | 04, 05, 08, 09 | Execução do `.exe`, saneamento no SQLite, APROVADO × REPROVADO |

---

## 3. Roteiro resumido do pitch (slides)

| Slide | Mensagem principal |
|---|---|
| 01 — Capa | Schulz Calibração: da planilha bruta ao certificado em segundos, com rastreabilidade no SQLite. |
| 02 — O problema | Planilhas soltas, erro de digitação, classificação manual e risco em auditoria ISO 9001. |
| 03 — Custo | Uma única planilha real tem 24 nomes com acento, 6 tolerâncias negativas e 6 de 14 parâmetros reprovados. |
| 04 — Solução | Fluxo automático: planilha bruta → saneamento → SQLite → certificado, em menos de 5 s. |
| 05 — Valor | Engenharia decide com objetividade; Qualidade tem evidência de auditoria; TI não precisa de servidor. |
| 06 — Arquitetura | Cinco camadas (interface, ingestão, domínio POO, persistência, SQLite) num executável PyInstaller. |
| 07 — Engenharia | Regras RN08–RN12, cálculo de média/desvio/erro e regra de aprovação em intervalo fechado. |
| 08 — Evidência de tela | O executável emitindo um cenário APROVADO e um REPROVADO. |
| 09 — Evidência no banco | JOIN mostrando os dois certificados e o saneamento gravado; 12/12 testes. |
| 10 — Ganhos e ROI | De ~40 min para menos de 1 min por certificado; ~65 h/mês liberadas (100 certificados/mês). |
| 11 — Roadmap | Integração ERP/MES, assinatura digital e dashboard gerencial. Encerramento. |

---

## 4. Roteiro de narração do vídeo (≈ 8 minutos)

> **Como gravar:** no Windows, `Win + Alt + R` (Xbox Game Bar) grava a janela ativa com o microfone. Também serve o OBS Studio. Gravem em 1080p, com o microfone próximo e o ambiente silencioso.

### Preparação (antes de gravar)

1. Usem a pasta `Demo_Schulz`, que já tem tudo:
   - `0_LIMPAR_ANTES_DE_GRAVAR.bat` — apaga banco e certificados de testes anteriores
   - `1_ABRIR_CALIBRACAO.bat` — abre a janela do Schulz Calibração
   - `2_MOSTRAR_BANCO.bat` — mostra o conteúdo do SQLite
   - `Teste_APROVADO.xlsx` — planilha de teste com dados inconsistentes
   - `Registro MMC.xlsx` — planilha real da Schulz
   - `Schulz_Calibracao.exe`, `07_gerador_certificado.py`, `04_classes.py`, `03_banco.sql`, `consultar_banco.py`
2. Dêem duplo clique em `0_LIMPAR_ANTES_DE_GRAVAR.bat`.
3. Deixem abertos: os slides em modo apresentação, a pasta `Demo_Schulz`, a página do GitHub e o `Teste_APROVADO.xlsx` no Excel, na aba **Report**.

> **Sobre o `.exe` no Windows 11:** o Controle Inteligente de Aplicativos bloqueia executáveis sem assinatura digital, e o `Schulz_Calibracao.exe` ainda não é assinado. Para a gravação, usem o `1_ABRIR_CALIBRACAO.bat`: ele roda o **mesmo código** que está dentro do `.exe`, pelo Python instalado, e abre a mesma janela. Não desliguem o Controle Inteligente de Aplicativos: depois de desligado, ele só volta reinstalando o Windows.

### Parte 1 — Abertura e problema (0:00 – 1:30)

**Gladson** *(slide 01)*:
> "Olá! Somos Gladson, Carla e Marx, do Projeto Aplicado I da UniSENAI. Vamos apresentar o **Schulz Calibração**, a solução que desenvolvemos para o laboratório de metrologia da Schulz S.A."

**Carla** *(slides 02 e 03)*:
> "Hoje cada calibração fica numa planilha isolada. O técnico digita tolerâncias, compara médias à mão e decide se o dispositivo passa. Só na planilha real que recebemos encontramos 24 nomes com acento, 6 tolerâncias negativas e 6 de 14 parâmetros fora da tolerância. Isso gera retrabalho e deixa a empresa vulnerável em auditorias ISO 9001."

### Parte 2 — Solução e estrutura do projeto (1:30 – 3:00)

**Marx** *(slides 04 e 05)*:
> "Nossa solução é um executável Windows. O técnico escolhe a planilha, clica em processar, e em segundos o sistema saneia os dados, grava no SQLite e emite o certificado com o status APROVADO ou REPROVADO."

**Gladson** *(slide 06, depois a página do GitHub)*:
> "A arquitetura tem cinco camadas: interface, ingestão e saneamento, domínio em POO, persistência com DAOs e o banco SQLite com chaves estrangeiras. No GitHub, cada entrega tem a sua pasta: AV01 com os requisitos, AV02 com o banco, AV03 com as classes, AV04 com o executável e AV05 com este pitch."

*(Mostrar rapidamente as pastas AV01 a AV05 no GitHub.)*

### Parte 3 — Execução ao vivo e saneamento (3:00 – 5:30)

**Marx** *(Excel com `Teste_APROVADO.xlsx`)*:
> "Esta é uma planilha com dados inconsistentes: nomes com acento como DIÂMETRO e POSIÇÃO, números com vírgula gravados como texto, tolerância inferior negativa e espaços sobrando no nome do parâmetro."

*(Duplo clique em `1_ABRIR_CALIBRACAO.bat`.)*
> "Esta é a interface do técnico. Um detalhe: o Windows 11 bloqueia executáveis sem assinatura digital, por isso aqui abrimos o mesmo código pelo Python — e é exatamente por isso que a assinatura digital está no nosso roadmap. Clico em **Procurar**, escolho a planilha `Teste_APROVADO.xlsx` e clico em **Processar e emitir certificado**."

*(Mostrar a mensagem e o resultado na janela.)*
> "Status do dispositivo: **APROVADO**. Os 14 parâmetros estão dentro da tolerância."

*(Duplo clique em `2_MOSTRAR_BANCO.bat`.)*
> "Agora a prova no banco. Os parâmetros foram gravados sem acento — 62P_POSICAO 1 —, a vírgula virou ponto decimal e a tolerância inferior ficou em valor absoluto, 0.01. O saneamento aconteceu antes de gravar."

### Parte 4 — Cenário REPROVADO e histórico (5:30 – 7:00)

**Marx** *(de volta à janela do Schulz Calibração)*:
> "Agora a planilha real da Schulz, `Registro MMC.xlsx`."

*(Procurar → selecionar → Processar.)*
> "Resultado: **REPROVADO**. Todos os diâmetros passaram, mas as seis posições estão fora do limite de 0,1 mm — a pior, 13P_POSICAO 1, com 0,959 mm, quase dez vezes o limite. Basta um parâmetro reprovado para reprovar o dispositivo."

*(Clicar em **Abrir certificado em PDF** e mostrar o documento; depois duplo clique de novo em `2_MOSTRAR_BANCO.bat`.)*
> "O certificado sai em PDF, pronto para imprimir ou enviar ao cliente: o status em vermelho no topo e cada parâmetro reprovado destacado na tabela. Também ficam salvos o texto e o CSV. E a consulta JOIN mostra os dois certificados no histórico: um APROVADO e um REPROVADO, ligados a equipamento, técnico e medições."

### Parte 5 — Ganhos e encerramento (7:00 – 8:30)

**Carla** *(slide 10)*:
> "O ganho é direto: de cerca de 40 minutos para menos de um minuto por certificado. Com 100 certificados por mês, são cerca de 65 horas devolvidas ao técnico. E sem inconsistência de nomenclatura, com histórico completo para auditoria."

**Gladson** *(slide 11)*:
> "Como próximos passos propomos integração com o ERP e o MES da Schulz, assinatura digital do certificado e do executável — para ele rodar liberado em qualquer Windows — e um dashboard gerencial. O código, o executável e a documentação estão no GitHub. Muito obrigado!"

---

## 5. Publicação do vídeo no YouTube

1. Em **studio.youtube.com**, clique em **Criar → Enviar vídeos** e selecione a gravação.
2. Título sugerido: *Schulz Calibração — Pitch e Demonstração (Projeto Aplicado I – UniSENAI)*.
3. Em **Visibilidade**, escolha **Não listado**. Não use "Privado": os professores não conseguem abrir.
4. Copie o link, abra numa **janela anônima** e confira se o vídeo toca sem login.
5. Cole o link na seção 1 deste documento e na capa dos slides.
