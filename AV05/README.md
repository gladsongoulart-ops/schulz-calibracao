# AV05 — Pitch Técnico-Comercial e Demonstração em Vídeo

**Equipe:** Gladson Goulart, Carla Tayna, Marx Braga Camilo

| Arquivo | Conteúdo |
|---|---|
| [`09_pitch_schulz.pdf`](09_pitch_schulz.pdf) | Slides do pitch (11 slides) |
| [`09_pitch_schulz.pptx`](09_pitch_schulz.pptx) | Mesmos slides, editáveis, com o roteiro de fala nas anotações |
| [`10_roteiro_pitch_video.md`](10_roteiro_pitch_video.md) | Ficha de entrega, divisão de papéis e roteiro do vídeo |
| [`gerar_pitch.py`](gerar_pitch.py) | Gera o `.pptx`; recebe o link do vídeo como argumento |
| [`consultar_banco.py`](consultar_banco.py) | Mostra no terminal os certificados, o JOIN e as medições do SQLite |
| [`evidencias/`](evidencias/) | Planilha de teste, certificados APROVADO e REPROVADO (PDF e texto) e consultas SQL |
| [`img/`](img/) | Telas do executável usadas nos slides |

## Cenários de teste

| Cenário | Planilha | Resultado |
|---|---|---|
| Dados inconsistentes, dentro da tolerância | `evidencias/Teste_APROVADO.xlsx` | **APROVADO** — 14 de 14 |
| Planilha real da Schulz | `../AV04/Registro MMC.xlsx` | **REPROVADO** — 8 de 14 |

A `Teste_APROVADO.xlsx` é uma planilha de teste montada pela equipe a partir da planilha real. As posições foram trazidas para dentro da tolerância de 0,1 mm e foram incluídas inconsistências de propósito para exercitar o saneamento: vírgula decimal em texto, tolerância negativa em texto e espaços extras no nome do parâmetro.

## Atualizar o link do vídeo nos slides

```bash
python gerar_pitch.py "https://youtu.be/SEU_VIDEO"
```

Depois exporte o `.pptx` para PDF pelo PowerPoint (**Arquivo → Exportar → PDF**).
