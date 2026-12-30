#!/usr/bin/env python3
"""
Gera um arquivo .cor (script PL/SQL Oracle) a partir dos arquivos Excel
encontrados em um diretório.

Estrutura do arquivo gerado:
  - Cabeçalho (SET SERVEROUTPUT ... DECLARE ... BEGIN): escrito UMA vez.
  - Um bloco BEGIN ... END; por tabela (aba), com os INSERTs linha a linha.
  - END; final: escrito UMA vez.

Regras:
  - Linha 1 de cada aba = nomes das colunas.
  - Cada linha seguinte vira um INSERT dentro do bloco da tabela.
  - Nome da tabela = nome da aba (padrão) ou nome do arquivo (--tabela arquivo).
  - Célula com o texto "sysdate" vira SYSDATE (função, sem aspas) no INSERT.
  - Linhas totalmente vazias são ignoradas; abas sem dados não geram bloco.
  - Linhas duplicadas (todas as colunas iguais) da mesma tabela são removidas
    antes de gerar o script, mesmo que estejam em abas/arquivos diferentes
    (desative com --manter-duplicadas).

Uso:
  python gerar_cor.py --dir ./excels --saida inserts.cor
  python gerar_cor.py --dir ./excels --saida inserts.cor --tabela arquivo --schema DBO
"""
import argparse
import re
import sys
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

# ---- escrito uma única vez, no início do arquivo -------------------------
CABECALHO = """SET SERVEROUTPUT ON SIZE 1000000
DECLARE 
    VS_COD_ERRO VARCHAR2(4000);
    VS_MSG_ERRO VARCHAR2(4000);
    ERRO_TRANSFERENCIA EXCEPTION;
    ERRO_TABELA_INEXISTENTE EXCEPTION;
    PRAGMA EXCEPTION_INIT(ERRO_TABELA_INEXISTENTE, -942);
    ERRO_PAI_NAO_ENCONTRADO EXCEPTION;
    PRAGMA EXCEPTION_INIT(ERRO_PAI_NAO_ENCONTRADO, -2291);

    TYPE T_LISTA IS TABLE OF VARCHAR2(32767) INDEX BY PLS_INTEGER;
    TYPE T_CONT  IS TABLE OF PLS_INTEGER INDEX BY VARCHAR2(300);
    VT_PEND_TAB T_LISTA;   -- INSERTs aguardando tabela pai (tabela)
    VT_PEND_SQL T_LISTA;   -- INSERTs aguardando tabela pai (comando)
    VT_ORDEM    T_LISTA;   -- tabelas na ordem em que foram processadas
    VT_OK       T_CONT;    -- contador: inseridos
    VT_DUP      T_CONT;    -- contador: duplicados (ignorados)
    VT_PAI      T_CONT;    -- contador: sem tabela pai ao final
    VT_ERR      T_CONT;    -- contador: blocos interrompidos por erro
    VN_BLOCO    PLS_INTEGER := 0;  -- inseridos no bloco atual

    PROCEDURE PR_REG (P_TAB VARCHAR2) IS
    BEGIN
        IF NOT VT_OK.EXISTS(P_TAB) THEN
            VT_OK(P_TAB)  := 0;
            VT_DUP(P_TAB) := 0;
            VT_PAI(P_TAB) := 0;
            VT_ERR(P_TAB) := 0;
            VT_ORDEM(VT_ORDEM.COUNT + 1) := P_TAB;
        END IF;
    END;

    -- Chamada no inicio de cada bloco de tabela.
    PROCEDURE PR_ABRE (P_TAB VARCHAR2) IS
    BEGIN
        PR_REG(P_TAB);
        VN_BLOCO := 0;
    END;

    -- Chamada quando o bloco falha: desconta o que sofreu ROLLBACK.
    PROCEDURE PR_FALHA (P_TAB VARCHAR2) IS
    BEGIN
        PR_REG(P_TAB);
        VT_OK(P_TAB)  := VT_OK(P_TAB) - VN_BLOCO;
        VT_ERR(P_TAB) := VT_ERR(P_TAB) + 1;
        VN_BLOCO := 0;
    END;

    -- Executa o INSERT.
    --  * Registro duplicado (ORA-00001): conta e segue para o proximo INSERT.
    --  * Pai nao encontrado (ORA-02291): guarda para nova tentativa no final.
    PROCEDURE PR_INSERT (P_TABELA VARCHAR2, P_SQL VARCHAR2) IS
    BEGIN
        EXECUTE IMMEDIATE P_SQL;
        VT_OK(P_TABELA) := VT_OK(P_TABELA) + 1;
        VN_BLOCO := VN_BLOCO + 1;
    EXCEPTION
        WHEN DUP_VAL_ON_INDEX THEN
            VT_DUP(P_TABELA) := VT_DUP(P_TABELA) + 1;
        WHEN ERRO_PAI_NAO_ENCONTRADO THEN
            VT_PEND_TAB(VT_PEND_TAB.COUNT + 1) := P_TABELA;
            VT_PEND_SQL(VT_PEND_SQL.COUNT + 1) := P_SQL;
    END;
    
    BEGIN
"""

# ---- repetido para cada tabela --------------------------------------------
BLOCO_INICIO = """      
      BEGIN
            dbms_output.put_line('...Tabela @TABELA@ ');
            PR_ABRE('@TABELA@');
            
"""

BLOCO_FIM = """
            
            COMMIT;
            
            EXCEPTION
            WHEN DUP_VAL_ON_INDEX THEN
                NULL;
                DBMS_OUTPUT.PUT_LINE('REGISTRO JA ESTA NA TABELA');
            WHEN ERRO_TABELA_INEXISTENTE THEN
                DBMS_OUTPUT.PUT_LINE('...TABELA NAO EXISTE: @TABELA@ ... NAO INSERIDO(S)');
                PR_FALHA('@TABELA@');
            WHEN OTHERS THEN
                ROLLBACK;
                PR_FALHA('@TABELA@');
                DBMS_OUTPUT.PUT_LINE('...NAO INSERIDO(S)... ERRO: ' || SQLERRM);
                VS_MSG_ERRO := VS_MSG_ERRO || ' - '|| SQLERRM || ' - ROLLBACK EXECUTADO!';
                --RAISE ERRO_TRANSFERENCIA;
      END;
"""

# ---- escrito uma única vez, no fim do arquivo -----------------------------
RODAPE = """
      -- Nova tentativa dos INSERTs que dependiam de tabela pai
      DECLARE
          VN_PROGRESSO BOOLEAN;
          VT_TAB T_LISTA;
          VT_SQL T_LISTA;
      BEGIN
          IF VT_PEND_SQL.COUNT > 0 THEN
              DBMS_OUTPUT.PUT_LINE('...' || VT_PEND_SQL.COUNT || ' INSERT(S) AGUARDANDO TABELA PAI. NOVA TENTATIVA...');
          END IF;

          WHILE VT_PEND_SQL.COUNT > 0 LOOP
              VN_PROGRESSO := FALSE;
              VT_TAB.DELETE;
              VT_SQL.DELETE;

              FOR I IN 1 .. VT_PEND_SQL.COUNT LOOP
                  BEGIN
                      EXECUTE IMMEDIATE VT_PEND_SQL(I);
                      VT_OK(VT_PEND_TAB(I)) := VT_OK(VT_PEND_TAB(I)) + 1;
                      VN_PROGRESSO := TRUE;
                  EXCEPTION
                      WHEN ERRO_PAI_NAO_ENCONTRADO THEN
                          VT_TAB(VT_TAB.COUNT + 1) := VT_PEND_TAB(I);
                          VT_SQL(VT_SQL.COUNT + 1) := VT_PEND_SQL(I);
                      WHEN DUP_VAL_ON_INDEX THEN
                          VT_DUP(VT_PEND_TAB(I)) := VT_DUP(VT_PEND_TAB(I)) + 1;
                          VN_PROGRESSO := TRUE;
                      WHEN OTHERS THEN
                          VT_ERR(VT_PEND_TAB(I)) := VT_ERR(VT_PEND_TAB(I)) + 1;
                          DBMS_OUTPUT.PUT_LINE('...NAO INSERIDO(S) ' || VT_PEND_TAB(I) || ' ERRO: ' || SQLERRM);
                  END;
              END LOOP;

              COMMIT;
              VT_PEND_TAB := VT_TAB;
              VT_PEND_SQL := VT_SQL;
              EXIT WHEN NOT VN_PROGRESSO;
          END LOOP;

          FOR I IN 1 .. VT_PEND_SQL.COUNT LOOP
              VT_PAI(VT_PEND_TAB(I)) := VT_PAI(VT_PEND_TAB(I)) + 1;
              DBMS_OUTPUT.PUT_LINE('...NAO INSERIDO(S) - PAI NAO ENCONTRADO: ' || VT_PEND_TAB(I) || ' - ' || SUBSTR(VT_PEND_SQL(I), 1, 200));
          END LOOP;
      END;

      -- Resumo: contador de inserts por bloco (tabela)
      DECLARE
          V_TAB    VARCHAR2(300);
          VN_T_OK  PLS_INTEGER := 0;
          VN_T_DUP PLS_INTEGER := 0;
          VN_T_PAI PLS_INTEGER := 0;
          VN_T_ERR PLS_INTEGER := 0;
      BEGIN
          DBMS_OUTPUT.PUT_LINE(' ');
          DBMS_OUTPUT.PUT_LINE('=========== RESUMO DE INSERTS POR TABELA ===========');
          FOR I IN 1 .. VT_ORDEM.COUNT LOOP
              V_TAB := VT_ORDEM(I);
              DBMS_OUTPUT.PUT_LINE(RPAD(V_TAB, 35) || ' INSERIDOS: ' || VT_OK(V_TAB)
                  || ' | DUPLICADOS: ' || VT_DUP(V_TAB)
                  || ' | SEM PAI: ' || VT_PAI(V_TAB)
                  || ' | ERROS: ' || VT_ERR(V_TAB));
              VN_T_OK  := VN_T_OK  + VT_OK(V_TAB);
              VN_T_DUP := VN_T_DUP + VT_DUP(V_TAB);
              VN_T_PAI := VN_T_PAI + VT_PAI(V_TAB);
              VN_T_ERR := VN_T_ERR + VT_ERR(V_TAB);
          END LOOP;
          DBMS_OUTPUT.PUT_LINE(RPAD('TOTAL', 35) || ' INSERIDOS: ' || VN_T_OK
              || ' | DUPLICADOS: ' || VN_T_DUP
              || ' | SEM PAI: ' || VN_T_PAI
              || ' | ERROS: ' || VN_T_ERR);
      END;

END;
"""

INDENT = " " * 12


def ident(nome: str) -> str:
    """Normaliza nome de tabela/coluna para identificador SQL simples."""
    nome = re.sub(r"\W+", "_", str(nome).strip(), flags=re.UNICODE).strip("_")
    return nome.upper() if nome else "COL"


def literal(v) -> str:
    """Converte um valor de célula em literal Oracle."""
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return "NULL"
    if isinstance(v, str) and v.strip().lower() == "sysdate":
        return "sysdate"  # função: avaliada na hora do insert, sem aspas
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, (int, float, Decimal)):
        return str(int(v)) if float(v).is_integer() else repr(v) if isinstance(v, float) else str(v)
    if isinstance(v, datetime):
        if v.time() == time(0, 0):  # só data
            return f"TO_DATE('{v:%d/%m/%Y}','DD/MM/YYYY')"
        return f"TO_DATE('{v:%d/%m/%Y %H:%M:%S}','DD/MM/YYYY HH24:MI:SS')"
    if isinstance(v, date):
        return f"TO_DATE('{v:%d/%m/%Y}','DD/MM/YYYY')"
    if isinstance(v, time):
        return f"'{v:%H:%M:%S}'"
    return "'" + str(v).replace("'", "''") + "'"


def insert_dinamico(tabela: str, colunas: str, valores) -> str:
    """INSERT via PR_INSERT (EXECUTE IMMEDIATE): tabela inexistente (ORA-00942) vira
    exceção em execução; duplicado (ORA-00001) é contado e ignorado; falta de registro
    pai (ORA-02291) fica para nova tentativa."""
    sql = (f"insert into {tabela} ({colunas}) \n{INDENT}"
           f"values ({', '.join(literal(v) for v in valores)})")
    if "]'" in sql:  # raro: evita conflito com o delimitador q'[ ]'
        return f"{INDENT}PR_INSERT('{tabela}', '{sql.replace(chr(39), chr(39) * 2)}');\n"
    return f"{INDENT}PR_INSERT('{tabela}', q'[{sql}]');\n"


def processar_arquivo(caminho: Path, out, modo_tabela: str, schema: str, estado: dict) -> int:
    """Escreve um bloco por aba (tabela) e retorna o total de INSERTs."""
    total = 0
    wb = load_workbook(caminho, read_only=True, data_only=True)
    try:
        for ws in wb.worksheets:
            linhas = ws.iter_rows(values_only=True)
            cabecalho = next(linhas, None)
            if not cabecalho:
                continue

            idx = [i for i, c in enumerate(cabecalho) if c not in (None, "")]
            if not idx:
                continue
            colunas = ",\t".join(ident(cabecalho[i]) for i in idx)

            base = caminho.stem if modo_tabela == "arquivo" else ws.title
            tabela = ident(base)
            if schema:
                tabela = f"{schema}.{tabela}"

            n = 0
            dup = 0
            for linha in linhas:
                valores = [linha[i] if i < len(linha) else None for i in idx]
                if all(v is None or (isinstance(v, str) and not v.strip()) for v in valores):
                    continue
                if estado["dedup"]:
                    chave = (tabela, colunas, tuple(literal(v) for v in valores))
                    if chave in estado["vistos"]:
                        dup += 1
                        continue
                    estado["vistos"].add(chave)
                if n == 0:  # só abre o bloco se houver dados
                    if not estado["cabecalho"]:
                        out.write(CABECALHO)
                        estado["cabecalho"] = True
                    out.write(BLOCO_INICIO.replace("@TABELA@", tabela))
                out.write(insert_dinamico(tabela, colunas, valores))
                n += 1

            estado["removidas"] += dup
            if n:
                out.write(BLOCO_FIM.replace("@TABELA@", tabela))
                extra = f" ({dup} duplicada(s) removida(s))" if dup else ""
                print(f"{caminho.name} [{tabela}]: {n} linhas{extra}")
                total += n
            elif dup:
                print(f"{caminho.name} [{tabela}]: 0 linhas ({dup} duplicada(s) removida(s))")
    finally:
        wb.close()
    return total


def main():
    p = argparse.ArgumentParser(description="Gera .cor (PL/SQL) a partir de Excel.")
    p.add_argument("--dir", default=".", help="Diretório com os arquivos Excel")
    p.add_argument("--saida", default="inserts.cor", help="Arquivo .cor de saída")
    p.add_argument("--tabela", choices=["aba", "arquivo"], default="aba",
                   help="Nome da tabela vem do nome da aba ou do arquivo")
    p.add_argument("--schema", default="", help="Schema opcional (ex.: DBO)")
    p.add_argument("--encoding", default="utf-8", help="Encoding de saída (ex.: latin-1)")
    p.add_argument("--recursivo", action="store_true", help="Busca em subpastas")
    p.add_argument("--manter-duplicadas", action="store_true",
                   help="Não remove linhas duplicadas (por padrão, são removidas)")
    a = p.parse_args()

    pasta = Path(a.dir)
    padrao = "**/*" if a.recursivo else "*"
    arquivos = sorted(
        f for f in pasta.glob(padrao)
        if f.suffix.lower() in (".xlsx", ".xlsm") and not f.name.startswith("~$")
    )
    if not arquivos:
        sys.exit(f"Nenhum arquivo Excel encontrado em {pasta.resolve()}")

    total = 0
    estado = {"cabecalho": False, "dedup": not a.manter_duplicadas, "vistos": set(), "removidas": 0}
    with open(a.saida, "w", encoding=a.encoding, newline="\n") as out:
        for arq in arquivos:
            total += processar_arquivo(arq, out, a.tabela, a.schema, estado)
        if estado["cabecalho"]:
            out.write(RODAPE)
    print(f"\nTotal: {total} INSERTs gravados em {a.saida}")
    if estado["removidas"]:
        print(f"Linhas duplicadas removidas: {estado['removidas']}")


if __name__ == "__main__":
    main()
