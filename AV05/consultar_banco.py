"""
consultar_banco.py — Mostra no terminal o conteúdo do schulz_calibracao.db.
Usado no vídeo da AV05 para comprovar a gravação e o saneamento no SQLite.

Uso:
    python consultar_banco.py                       (banco na pasta atual)
    python consultar_banco.py caminho\\schulz_calibracao.db
"""
import sqlite3
import sys
from pathlib import Path

banco = Path(sys.argv[1]) if len(sys.argv) > 1 else Path("schulz_calibracao.db")
if not banco.exists():
    sys.exit(f"Banco não encontrado: {banco.resolve()}")

conn = sqlite3.connect(banco)


def mostrar(titulo: str, sql: str) -> None:
    print("\n" + "=" * 78)
    print(titulo)
    print("=" * 78)
    cur = conn.execute(sql)
    colunas = [d[0] for d in cur.description]
    linhas = [[("" if v is None else str(v)) for v in l] for l in cur.fetchall()]
    larg = [max(len(c), *(len(l[i]) for l in linhas)) if linhas else len(c)
            for i, c in enumerate(colunas)]
    print("  ".join(c.ljust(w) for c, w in zip(colunas, larg)))
    print("  ".join("-" * w for w in larg))
    for l in linhas:
        print("  ".join(v.ljust(w) for v, w in zip(l, larg)))


mostrar("1. HISTÓRICO DE CERTIFICADOS",
        "SELECT id_certificado AS id, numero, data_calibracao, status "
        "FROM certificado ORDER BY id_certificado")

mostrar("2. CONSULTA RELACIONAL (JOIN certificado x equipamento x tecnico x medicao)", """
    SELECT c.numero, e.codigo AS equipamento, t.nome AS tecnico,
           COUNT(m.id_medicao) AS medicoes,
           SUM(m.status = 'APROVADO')  AS aprovadas,
           SUM(m.status = 'REPROVADO') AS reprovadas,
           c.status
    FROM certificado c
    JOIN equipamento e ON e.id_equipamento = c.id_equipamento
    JOIN tecnico     t ON t.id_tecnico     = c.id_tecnico
    JOIN medicao     m ON m.id_certificado = c.id_certificado
    GROUP BY c.id_certificado
    ORDER BY c.id_certificado""")

mostrar("3. MEDIÇÕES GRAVADAS (nomes sem acento, tolerância absoluta, ponto decimal)", """
    SELECT m.id_certificado AS cert, m.parametro, m.valor_nominal AS nominal,
           m.tol_mais, m.tol_menos, ROUND(m.media, 6) AS media, m.status
    FROM medicao m
    ORDER BY m.id_certificado, m.id_medicao""")

conn.close()
