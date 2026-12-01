# AV01 — Requisitos e Regras de Higienização

**Unidade Curricular:** Projeto Aplicado I  
**Empresa parceira:** Schulz S.A.  
**Equipe:** Marx Braga Camilo, Gladson Goulart, Carla Tayna, Yorman Hernandez

Levantamento dos gargalos operacionais do Laboratório de Metrologia da Schulz S.A. e formalização das regras de negócio e de higienização dos dados que orientam as entregas seguintes.

## Gargalos identificados

- **Nomenclatura inconsistente** — o mesmo parâmetro escrito de formas diferentes entre planilhas, impedindo comparação histórica.
- **Falta de rastreabilidade** — nenhum vínculo formal entre ensaio, técnico executante e solicitante.
- **Risco de erro de cálculo** — média, desvio padrão e classificação feitos à mão.

## Regras de negócio e higienização

| Regra | Descrição | Exemplo |
|---|---|---|
| RN01 | Medição incompleta é bloqueada antes de qualquer SQL | `medida2 = " "` → erro de validação |
| RN02 | Média aritmética de duas leituras | (m1 + m2) / 2 |
| RN03 | Desvio padrão amostral (n−1) | `statistics.stdev` |
| RN04 | Classificação em intervalo fechado | nominal − tol_menos ≤ x̄ ≤ nominal + tol_mais |
| RN07 | Erro = valor obtido − valor nominal | 6,078729 − 6,075 = +0,003729 |
| RN08 | Normalizar acentuação | `62P_DIÂMETRO 1` → `62P_DIAMETRO 1` |
| RN09 | Descartar placeholders | `---`, `N/A`, `00/00/0000` → vazio |
| RN10 | Converter vírgula decimal | `6,0787295` → `6.0787295` |
| RN11 | Normalizar tolerância para absoluto | `-0,01` → `0.01` |
| RN12 | Converter data BR para ISO | `26/08/2026` → `2026-08-26` |

## Onde as regras foram implementadas

| Regra | Arquivo |
|---|---|
| RN01–RN04, RN07 | [`AV03/04_classes.py`](../AV03/04_classes.py) — classe `Medicao` e `Certificado` |
| RN08–RN12 | [`AV04/07_gerador_certificado.py`](../AV04/07_gerador_certificado.py) — módulo de saneamento |
