import os
import sqlite3
from datetime import datetime

import pandas as pd
from flask import (
    Flask, render_template, request,
    redirect, url_for, flash, send_file
)

import openpyxl
from openpyxl import Workbook
import tempfile

# =========================================================
# CONFIGURAÇÕES BÁSICAS
# =========================================================
DATABASE = "vagas.db"

# Arquivo original vindo do time de rede
CSV_PATH_ORIGINAL = "AderenciaQUANTRedePraça - TD_Vagas (4).csv"
# Arquivo espelho, que o sistema vai atualizar
CSV_PATH_USO = "Aderencia_BASE_ATUALIZADA.csv"

# Detalhes dos prestadores (CNPJ, celular, e-mail etc.)
DETALHES_CSV = "CNPJ_parte(1.1).csv"
# Planilha com Nome fantasia / Grupo de serviços / Praça - cliq
PRESTADORES_CSV = "Resultado_vagas_prestadores(TESTE) - Resultado_vagas_prestadores(TESTE).csv.csv"

app = Flask(__name__)
app.secret_key = "segredo-super-simples"


# =========================================================
# FUNÇÕES AUXILIARES
# =========================================================
def _safe_str(valor):
    return str(valor).strip() if pd.notna(valor) else None


def get_db():
    conn = sqlite3.connect(DATABASE)
    conn.row_factory = sqlite3.Row
    return conn


# =========================================================
# INICIALIZAÇÃO DO BANCO + IMPORTAÇÃO DAS PLANILHAS
# =========================================================
def init_db_from_csv():
    """
    Cria as tabelas necessárias e carrega os dados iniciais:
    - services            (serviço + praça + vagas totais)
    - movimentos          (histórico de consumo / adição)
    - prestadores         (prestador x serviço x praça)
    - prestador_bloqueado (prestador já usado naquele serviço/praça)
    - prestador_detalhes  (dados da planilha CNPJ_parte(1.1).csv)
    - CSV espelho de vagas (Aderencia_BASE_ATUALIZADA.csv)
    """
    conn = get_db()
    cur = conn.cursor()

    # --------------------- TABELAS BÁSICAS ---------------------

    # Serviços
    cur.execute("""
        CREATE TABLE IF NOT EXISTS services (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_servico TEXT NOT NULL,
            praca TEXT NOT NULL,
            vagas_abertas_total INTEGER DEFAULT 0,
            vagas_urgentes_total INTEGER DEFAULT 0
        );
    """)

    # Movimentos (histórico)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS movimentos (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            service_id INTEGER NOT NULL,
            data TEXT NOT NULL,
            tipo TEXT NOT NULL,          -- 'ABERTA' ou 'URGENTE'
            quantidade INTEGER NOT NULL,
            observacao TEXT,
            prestador_nome TEXT,
            FOREIGN KEY (service_id) REFERENCES services(id)
        );
    """)

    # Prestadores base (Nome fantasia / Grupo / Praça)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS prestadores (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_fantasia TEXT NOT NULL,
            grupo_servico TEXT NOT NULL,
            praca_cliq TEXT NOT NULL
        );
    """)

    # Prestadores que já foram aprovados em um serviço/praça
    cur.execute("""
        CREATE TABLE IF NOT EXISTS prestador_bloqueado (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_fantasia TEXT NOT NULL,
            servico TEXT NOT NULL,
            praca TEXT NOT NULL
        );
    """)

    # Detalhes dos prestadores (CNPJ, celular, e-mail, etc.)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS prestador_detalhes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            nome_fantasia TEXT UNIQUE NOT NULL,
            nome TEXT,
            cnpj TEXT,
            situacao_cadastral TEXT,
            data_cadastro TEXT,
            celular TEXT,
            email TEXT,
            grupo_servicos TEXT,
            lojas TEXT,
            avaliacao_media TEXT,
            loja_indicou TEXT,
            estado TEXT,
            regiao TEXT,
            areas_primarias TEXT,
            areas_secundarias TEXT,
            recebimento_os TEXT,
            status TEXT,
            data_ultimo_login TEXT,
            versao_portal TEXT
        );
    """)
    conn.commit()

    # --------------------- DETALHES DOS PRESTADORES ---------------------
    cur.execute("SELECT COUNT(*) AS total FROM prestador_detalhes;")
    total_det = cur.fetchone()["total"]

    if total_det == 0 and os.path.exists(DETALHES_CSV):
        dfd = pd.read_csv(DETALHES_CSV)

        colunas = [
            "Situação Cadastral",
            "Nome",
            "Nome fantasia",
            "CNPJ",
            "Data do cadastro",
            "Celular",
            "Email",
            "Grupo de serviços",
            "Lojas",
            "Avaliação Média",
            "Loja que indicou",
            "Estado",
            "Região",
            "Áreas primárias",
            "Áreas secundárias",
            "Recebimento de OS",
            "Status",
            "Data do último login",
            "Versão do Portal"
        ]

        base = dfd[colunas].copy()
        base = base.dropna(subset=["Nome fantasia"])
        base = base.drop_duplicates(subset=["Nome fantasia"], keep="first")

        for _, row in base.iterrows():
            cur.execute("""
                INSERT INTO prestador_detalhes (
                    nome_fantasia,
                    nome,
                    cnpj,
                    situacao_cadastral,
                    data_cadastro,
                    celular,
                    email,
                    grupo_servicos,
                    lojas,
                    avaliacao_media,
                    loja_indicou,
                    estado,
                    regiao,
                    areas_primarias,
                    areas_secundarias,
                    recebimento_os,
                    status,
                    data_ultimo_login,
                    versao_portal
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                str(row["Nome fantasia"]).strip(),
                _safe_str(row["Nome"]),
                _safe_str(row["CNPJ"]),
                _safe_str(row["Situação Cadastral"]),
                _safe_str(row["Data do cadastro"]),
                _safe_str(row["Celular"]),
                _safe_str(row["Email"]),
                _safe_str(row["Grupo de serviços"]),
                _safe_str(row["Lojas"]),
                _safe_str(row["Avaliação Média"]),
                _safe_str(row["Loja que indicou"]),
                _safe_str(row["Estado"]),
                _safe_str(row["Região"]),
                _safe_str(row["Áreas primárias"]),
                _safe_str(row["Áreas secundárias"]),
                _safe_str(row["Recebimento de OS"]),
                _safe_str(row["Status"]),
                _safe_str(row["Data do último login"]),
                _safe_str(row["Versão do Portal"]),
            ))
        conn.commit()

    # --------------------- PRESTADORES BASE ---------------------
    cur.execute("SELECT COUNT(*) AS total FROM prestadores;")
    total_prest = cur.fetchone()["total"]

    if total_prest == 0 and os.path.exists(PRESTADORES_CSV):
        dfp = pd.read_csv(PRESTADORES_CSV)

        base_p = dfp[["Nome fantasia", "Grupo de serviços", "Praça - cliq"]].copy()
        base_p = base_p.dropna(subset=["Nome fantasia", "Grupo de serviços", "Praça - cliq"])

        for _, row in base_p.iterrows():
            cur.execute("""
                INSERT INTO prestadores (nome_fantasia, grupo_servico, praca_cliq)
                VALUES (?, ?, ?)
            """, (
                str(row["Nome fantasia"]).strip(),
                str(row["Grupo de serviços"]).strip(),
                str(row["Praça - cliq"]).strip()
            ))
        conn.commit()

    # --------------------- SERVICES / CSV DE USO ---------------------
    cur.execute("SELECT COUNT(*) AS total FROM services;")
    total_services = cur.fetchone()["total"]

    # Se ainda não existe o CSV de uso, criar a partir do original
    if (not os.path.exists(CSV_PATH_USO)) and os.path.exists(CSV_PATH_ORIGINAL):
        df_original = pd.read_csv(CSV_PATH_ORIGINAL)
        df_original = df_original.loc[:, ~df_original.columns.str.contains("Unnamed")]
        df_original.to_csv(CSV_PATH_USO, index=False, encoding="utf-8-sig")

    # --------------------- IMPORTAR SERVIÇOS ---------------------
    if total_services == 0 and os.path.exists(CSV_PATH_USO):
        df = pd.read_csv(CSV_PATH_USO)

        # Remover linha duplicada de cabeçalho
        df = df[df["Vagas Abertas"] != "Vagas Abertas"]
        df = df[df["Vagas Urgentes"] != "Vagas Urgentes"]

        col_serv = "NOME_SERVICO"
        col_praca = "PRAÇA"
        col_abertas = "Vagas Abertas"
        col_urgentes = "Vagas Urgentes"

        df[col_abertas] = pd.to_numeric(df[col_abertas], errors="coerce").fillna(0).astype(int)
        df[col_urgentes] = pd.to_numeric(df[col_urgentes], errors="coerce").fillna(0).astype(int)

        required_cols = [col_serv, col_praca, col_abertas, col_urgentes]
        for c in required_cols:
            if c not in df.columns:
                raise ValueError(
                    f"Coluna obrigatória '{c}' não encontrada no CSV. "
                    f"Colunas disponíveis: {list(df.columns)}"
                )

        for _, row in df.iterrows():
            cur.execute("""
                INSERT INTO services (nome_servico, praca, vagas_abertas_total, vagas_urgentes_total)
                VALUES (?, ?, ?, ?)
            """, (
                str(row[col_serv]).strip(),
                str(row[col_praca]).strip(),
                int(row[col_abertas]),
                int(row[col_urgentes])
            ))
        conn.commit()

    conn.close()


# =========================================================
# CÁLCULO DE SALDOS (USADO PELO DASHBOARD E OUTRAS TELAS)
# =========================================================
def calcula_saldos():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT
            s.id,
            s.nome_servico,
            s.praca,
            s.vagas_abertas_total,
            s.vagas_urgentes_total,
            COALESCE(SUM(CASE WHEN m.tipo='ABERTA' THEN m.quantidade END),0) AS usadas_abertas,
            COALESCE(SUM(CASE WHEN m.tipo='URGENTE' THEN m.quantidade END),0) AS usadas_urgentes
        FROM services s
        LEFT JOIN movimentos m ON m.service_id = s.id
        GROUP BY s.id
        ORDER BY s.nome_servico, s.praca
    """)

    rows = cur.fetchall()
    conn.close()

    resultado = []
    for r in rows:
        saldo_abertas = max(0, r["vagas_abertas_total"] - r["usadas_abertas"])
        saldo_urgentes = max(0, r["vagas_urgentes_total"] - r["usadas_urgentes"])

        resultado.append({
            "id": r["id"],
            "nome_servico": r["nome_servico"],
            "praca": r["praca"],
            "vagas_abertas_total": r["vagas_abertas_total"],
            "vagas_urgentes_total": r["vagas_urgentes_total"],
            "usadas_abertas": r["usadas_abertas"],
            "usadas_urgentes": r["usadas_urgentes"],
            "saldo_abertas": saldo_abertas,
            "saldo_urgentes": saldo_urgentes,
        })
    return resultado


# =========================================================
# ATUALIZAR PLANILHA ESPELHO (CSV_PATH_USO)
# =========================================================
def atualizar_planilha_base(servico, praca, delta_abertas, delta_urgentes):
    if not os.path.exists(CSV_PATH_USO):
        print("[ERRO] CSV de uso não encontrado.")
        return

    df = pd.read_csv(CSV_PATH_USO)

    col_serv = "NOME_SERVICO"
    col_praca = "PRAÇA"
    col_abertas = "Vagas Abertas"
    col_urgentes = "Vagas Urgentes"

    df[col_abertas] = pd.to_numeric(df[col_abertas], errors="coerce").fillna(0).astype(int)
    df[col_urgentes] = pd.to_numeric(df[col_urgentes], errors="coerce").fillna(0).astype(int)

    if col_serv not in df.columns or col_praca not in df.columns:
        print("[ERRO] Colunas esperadas não existem na base de uso.")
        print("Colunas atuais:", df.columns.tolist())
        return

    filtro = (df[col_serv] == servico) & (df[col_praca] == praca)

    if not filtro.any():
        print(f"[ERRO] Serviço/Praça não encontrado na base: {servico} / {praca}")
        return

    df.loc[filtro, col_abertas] = df.loc[filtro, col_abertas] + delta_abertas
    df.loc[filtro, col_urgentes] = df.loc[filtro, col_urgentes] + delta_urgentes

    df[col_abertas] = df[col_abertas].clip(lower=0)
    df[col_urgentes] = df[col_urgentes].clip(lower=0)

    df.to_csv(CSV_PATH_USO, index=False, encoding="utf-8-sig")
    print(f"[OK] Base atualizada para: {servico} / {praca}")


# =========================================================
# EXCEL DE BACKUP
# =========================================================
def salvar_em_excel(dados):
    arquivo = "historico_vagas.xlsx"

    if not os.path.exists(arquivo):
        wb = Workbook()
        ws = wb.active
        ws.title = "Historico"
        ws.append([
            "Data", "Serviço", "Praça", "Tipo",
            "Quantidade", "Prestador", "Observação",
            "Saldo Abertas", "Saldo Urgentes"
        ])
        wb.save(arquivo)

    wb = openpyxl.load_workbook(arquivo)
    ws = wb["Historico"]
    ws.append([
        dados["data"],
        dados["servico"],
        dados["praca"],
        dados["tipo"],
        dados["quantidade"],
        dados.get("prestador", ""),
        dados["observacao"],
        dados["saldo_abertas"],
        dados["saldo_urgentes"],
    ])
    wb.save(arquivo)


# =========================================================
# ROTAS
# =========================================================

# ------------------ DASHBOARD ------------------
@app.route("/")
def index():
    dados = calcula_saldos()
    return render_template("index.html", dados=dados)


# ------------------ DETALHE SERVIÇO ------------------
@app.route("/servico/<int:service_id>", methods=["GET", "POST"])
def detalhe_servico(service_id):
    # Serviço e saldos atuais
    dados_lista = calcula_saldos()
    dados = next((d for d in dados_lista if d["id"] == service_id), None)

    if not dados:
        flash("Serviço não encontrado.", "danger")
        return redirect(url_for("index"))

    # Histórico do serviço
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
        SELECT data, tipo, quantidade, observacao, prestador_nome
        FROM movimentos
        WHERE service_id = ?
        ORDER BY data DESC
    """, (service_id,))
    historico = cur.fetchall()
    conn.close()

    # Prestadores disponíveis para esse serviço + praça (e não bloqueados)
    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
        SELECT p.id, p.nome_fantasia
        FROM prestadores p
        WHERE p.grupo_servico = ?
          AND p.praca_cliq = ?
          AND p.nome_fantasia NOT IN (
                SELECT nome_fantasia
                FROM prestador_bloqueado
                WHERE servico = ? AND praca = ?
          )
        ORDER BY p.nome_fantasia
    """, (
        dados["nome_servico"], dados["praca"],
        dados["nome_servico"], dados["praca"]
    ))
    prestadores = cur.fetchall()
    conn.close()

    # --------- CONSUMIR VAGAS ---------
    if request.method == "POST" and request.form.get("acao") == "consumir":

        prestador_nome = request.form.get("prestador_nome", "").strip() or None
        qtd_abertas = int(request.form.get("qtd_abertas") or 0)
        qtd_urgentes = int(request.form.get("qtd_urgentes") or 0)
        observacao = request.form.get("observacao", "")

        if qtd_abertas > dados["saldo_abertas"] or qtd_urgentes > dados["saldo_urgentes"]:
            flash("Quantidade maior que o saldo disponível!", "danger")
            return redirect(url_for("detalhe_servico", service_id=service_id))

        now = datetime.now().isoformat(timespec="seconds")

        conn = get_db()
        cur = conn.cursor()

        if qtd_abertas > 0:
            cur.execute("""
                INSERT INTO movimentos (service_id, data, tipo, quantidade, observacao, prestador_nome)
                VALUES (?, ?, 'ABERTA', ?, ?, ?)
            """, (service_id, now, qtd_abertas, observacao, prestador_nome))

        if qtd_urgentes > 0:
            cur.execute("""
                INSERT INTO movimentos (service_id, data, tipo, quantidade, observacao, prestador_nome)
                VALUES (?, ?, 'URGENTE', ?, ?, ?)
            """, (service_id, now, qtd_urgentes, observacao, prestador_nome))

        conn.commit()
        conn.close()

        if prestador_nome:
            conn = get_db()
            cur = conn.cursor()
            cur.execute("""
                INSERT INTO prestador_bloqueado (nome_fantasia, servico, praca)
                VALUES (?, ?, ?)
            """, (prestador_nome, dados["nome_servico"], dados["praca"]))
            conn.commit()
            conn.close()

        salvar_em_excel({
            "data": now,
            "servico": dados["nome_servico"],
            "praca": dados["praca"],
            "tipo": "CONSUMO",
            "quantidade": qtd_abertas + qtd_urgentes,
            "prestador": prestador_nome or "",
            "observacao": observacao,
            "saldo_abertas": dados["saldo_abertas"] - qtd_abertas,
            "saldo_urgentes": dados["saldo_urgentes"] - qtd_urgentes,
        })

        atualizar_planilha_base(
            dados["nome_servico"], dados["praca"],
            delta_abertas=-qtd_abertas,
            delta_urgentes=-qtd_urgentes
        )

        flash("Vagas consumidas com sucesso!", "success")
        return redirect(url_for("detalhe_servico", service_id=service_id))

    # --------- ADICIONAR VAGAS ---------
    if request.method == "POST" and request.form.get("acao") == "adicionar":
        add_abertas = int(request.form.get("add_abertas") or 0)
        add_urgentes = int(request.form.get("add_urgentes") or 0)

        if add_abertas <= 0 and add_urgentes <= 0:
            flash("Informe uma quantidade válida!", "warning")
            return redirect(url_for("detalhe_servico", service_id=service_id))

        now = datetime.now().isoformat(timespec="seconds")

        conn = get_db()
        cur = conn.cursor()
        cur.execute("""
            UPDATE services
            SET vagas_abertas_total = vagas_abertas_total + ?,
                vagas_urgentes_total = vagas_urgentes_total + ?
            WHERE id = ?
        """, (add_abertas, add_urgentes, service_id))
        conn.commit()
        conn.close()

        salvar_em_excel({
            "data": now,
            "servico": dados["nome_servico"],
            "praca": dados["praca"],
            "tipo": "ADICIONADAS",
            "quantidade": add_abertas + add_urgentes,
            "prestador": "",
            "observacao": "Aumento manual de vagas",
            "saldo_abertas": dados["saldo_abertas"] + add_abertas,
            "saldo_urgentes": dados["saldo_urgentes"] + add_urgentes,
        })

        atualizar_planilha_base(
            dados["nome_servico"], dados["praca"],
            delta_abertas=add_abertas,
            delta_urgentes=add_urgentes
        )

        flash("Vagas adicionadas com sucesso!", "success")
        return redirect(url_for("detalhe_servico", service_id=service_id))

    return render_template("detalhe.html", s=dados, historico=historico, prestadores=prestadores)


# ------------------ NOVO SERVIÇO ------------------
@app.route("/novo", methods=["GET", "POST"])
def novo_servico():
    if request.method == "POST":
        nome_servico = request.form.get("nome_servico", "")
        praca = request.form.get("praca", "")
        vagas_abertas = int(request.form.get("vagas_abertas") or 0)
        vagas_urgentes = int(request.form.get("vagas_urgentes") or 0)

        conn = get_db()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO services (nome_servico, praca, vagas_abertas_total, vagas_urgentes_total)
            VALUES (?, ?, ?, ?)
        """, (nome_servico, praca, vagas_abertas, vagas_urgentes))
        conn.commit()
        conn.close()

        flash("Serviço criado com sucesso!", "success")
        return redirect(url_for("index"))

    return render_template("novo.html")


# ------------------ PRESTADORES ------------------
@app.route("/prestadores", methods=["GET", "POST"])
def prestadores_view():
    tipo_filtro = request.args.get("tipo", "")
    min_total = request.args.get("min_total", "")
    min_total = int(min_total) if min_total.isdigit() else 0

    # --------- NOVO FILTRO POR CNPJ (NORMALIZADO) ---------
    busca_cnpj_param = request.args.get("cnpj", "").strip()
    # deixa só dígitos: remove ponto, barra, traço, espaço etc.
    busca_cnpj = "".join(ch for ch in busca_cnpj_param if ch.isdigit())
    # NOVOS FILTROS -----------------------------
    busca_servico = request.args.get("servico", "").strip().upper()
    busca_praca   = request.args.get("praca", "").strip().upper()




    # --------- AÇÕES DE POST (APROVAR / APROVAR TUDO) ---------
    if request.method == "POST":
        prestador_id = int(request.form.get("prestador_id"))
        acao = request.form.get("acao", "")

        # ------------- APROVAR TODOS OS SERVIÇOS DO PRESTADOR -------------
        if acao == "aprovar_tudo":
            conn = get_db()
            cur = conn.cursor()

            cur.execute(
                "SELECT nome_fantasia FROM prestadores WHERE id = ?",
                (prestador_id,),
            )
            prest = cur.fetchone()

            if not prest:
                conn.close()
                flash("Prestador não encontrado.", "danger")
                return redirect(url_for("prestadores_view"))

            nome_prest = prest["nome_fantasia"]

            cur.execute("""
                SELECT p.grupo_servico, p.praca_cliq
                FROM prestadores p
                WHERE p.nome_fantasia = ?
                  AND NOT EXISTS (
                        SELECT 1 FROM prestador_bloqueado b
                        WHERE b.nome_fantasia = p.nome_fantasia
                          AND b.servico       = p.grupo_servico
                          AND b.praca         = p.praca_cliq
                  )
            """, (nome_prest,))
            servicos = cur.fetchall()
            conn.close()

            if not servicos:
                flash("Nenhum serviço disponível para aprovar para esse prestador.", "warning")
                return redirect(url_for("prestadores_view"))

            for s in servicos:
                grupo = s["grupo_servico"]
                praca = s["praca_cliq"]

                saldos = calcula_saldos()
                serv = next(
                    (x for x in saldos if x["nome_servico"] == grupo and x["praca"] == praca),
                    None
                )
                if not serv:
                    continue

                saldo_abertas = serv["saldo_abertas"]
                saldo_urgentes = serv["saldo_urgentes"]

                if saldo_abertas <= 0 and saldo_urgentes <= 0:
                    continue

                if saldo_abertas > 0:
                    tipo = "ABERTA"
                    delta_abertas = -1
                    delta_urgentes = 0
                else:
                    tipo = "URGENTE"
                    delta_abertas = 0
                    delta_urgentes = -1

                now = datetime.now().isoformat(timespec="seconds")

                conn = get_db()
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO movimentos (service_id, data, tipo, quantidade, observacao, prestador_nome)
                    VALUES (?, ?, ?, 1, 'Aprovação total automática', ?)
                """, (serv["id"], now, tipo, nome_prest))
                conn.commit()
                conn.close()

                atualizar_planilha_base(grupo, praca, delta_abertas, delta_urgentes)

                conn = get_db()
                cur = conn.cursor()
                cur.execute("""
                    INSERT INTO prestador_bloqueado (nome_fantasia, servico, praca, data_registro)
                    VALUES (?, ?, ?, ?)
                """, (nome_prest, grupo, praca, now))
                conn.commit()
                conn.close()

            flash(f"Todos os serviços de {nome_prest} foram aprovados!", "success")
            return redirect(url_for("prestadores_view"))

        # ------------- APROVAR APENAS UM SERVIÇO -------------
        conn = get_db()
        cur = conn.cursor()
        cur.execute("""
            SELECT nome_fantasia, grupo_servico, praca_cliq
            FROM prestadores
            WHERE id = ?
        """, (prestador_id,))
        p = cur.fetchone()
        conn.close()

        if not p:
            flash("Prestador não encontrado.", "danger")
            return redirect(url_for("prestadores_view"))

        nome_prest = p["nome_fantasia"]
        servico_prest = p["grupo_servico"]
        praca_prest = p["praca_cliq"]

        saldos = calcula_saldos()
        serv = next(
            (s for s in saldos
             if s["nome_servico"] == servico_prest and s["praca"] == praca_prest),
            None
        )

        if not serv:
            flash("Nenhum serviço encontrado para esse prestador (serviço/praça).", "warning")
            return redirect(url_for("prestadores_view"))

        saldo_abertas = serv["saldo_abertas"]
        saldo_urgentes = serv["saldo_urgentes"]

        if saldo_abertas <= 0 and saldo_urgentes <= 0:
            flash("Não há vagas disponíveis para esse serviço e praça.", "warning")
            return redirect(url_for("prestadores_view"))

        if saldo_abertas > 0:
            tipo = "ABERTA"
            delta_abertas = -1
            delta_urgentes = 0
        else:
            tipo = "URGENTE"
            delta_abertas = 0
            delta_urgentes = -1

        now = datetime.now().isoformat(timespec="seconds")

        conn = get_db()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO movimentos (service_id, data, tipo, quantidade, observacao, prestador_nome)
            VALUES (?, ?, ?, 1, ?, ?)
        """, (
            serv["id"],
            now,
            tipo,
            "Aprovado via tela de prestadores",
            nome_prest
        ))
        conn.commit()
        conn.close()

        salvar_em_excel({
            "data": now,
            "servico": serv["nome_servico"],
            "praca": serv["praca"],
            "tipo": f"APROVACAO_{tipo}",
            "quantidade": 1,
            "prestador": nome_prest,
            "observacao": "Aprovado via tela de prestadores",
            "saldo_abertas": saldo_abertas + delta_abertas,
            "saldo_urgentes": saldo_urgentes + delta_urgentes,
        })

        atualizar_planilha_base(
            serv["nome_servico"],
            serv["praca"],
            delta_abertas=delta_abertas,
            delta_urgentes=delta_urgentes
        )

        conn = get_db()
        cur = conn.cursor()
        cur.execute("""
            INSERT INTO prestador_bloqueado (nome_fantasia, servico, praca, data_registro)
            VALUES (?, ?, ?, ?)
        """, (nome_prest, servico_prest, praca_prest, now))
        conn.commit()
        conn.close()

        flash(f"Prestador {nome_prest} aprovado para {servico_prest} / {praca_prest}.", "success")
        return redirect(url_for("prestadores_view"))

    # --------- LISTAGEM (GET) ---------
    saldos = calcula_saldos()
    mapa_saldos = {(s["nome_servico"], s["praca"]): s for s in saldos}

    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
        SELECT 
            p.id,
            p.nome_fantasia,
            p.grupo_servico,
            p.praca_cliq,
            d.nome AS nome_real,
            d.cnpj,
            d.situacao_cadastral,
            d.estado,
            d.regiao,
            d.avaliacao_media,
            d.data_ultimo_login,
            d.celular,
            d.email,
            d.lojas,
            d.areas_primarias,
            d.areas_secundarias,
            d.status AS status_portal
        FROM prestadores p
        LEFT JOIN prestador_detalhes d
            ON d.nome_fantasia = p.nome_fantasia
        ORDER BY p.nome_fantasia
    """)
    rows = cur.fetchall()
    
    

    prestadores = []
    for r in rows:

        # ----- SALDOS -----
        key = (r["grupo_servico"], r["praca_cliq"])
        serv = mapa_saldos.get(key)

        cur.execute("""
            SELECT data_registro 
            FROM prestador_bloqueado
            WHERE nome_fantasia = ? AND servico = ? AND praca = ?
            LIMIT 1
        """, (r["nome_fantasia"], r["grupo_servico"], r["praca_cliq"]))
        bloqueio = cur.fetchone()

        ja_bloqueado = bloqueio is not None
        data_bloqueio = bloqueio["data_registro"] if bloqueio else None

        # --------- FILTRO POR CNPJ ---------
        if busca_cnpj:
            cnpj_val = r["cnpj"] or ""
            cnpj_limpo = "".join(ch for ch in str(cnpj_val) if ch.isdigit())
            if busca_cnpj not in cnpj_limpo:
                continue

        # --------- FILTRO POR SERVIÇO ---------
        if busca_servico:
            if busca_servico not in str(r["grupo_servico"]).upper():
                continue

        # --------- FILTRO POR PRAÇA ---------
        if busca_praca:
            if busca_praca not in str(r["praca_cliq"]).upper():
                continue

        # --------- SALDOS DO SERVIÇO ---------
        if serv:
            saldo_abertas = serv["saldo_abertas"]
            saldo_urgentes = serv["saldo_urgentes"]
            tem_servico = True
        else:
            saldo_abertas = 0
            saldo_urgentes = 0
            tem_servico = False

        total_vagas = saldo_abertas + saldo_urgentes

        # --------- FILTROS QUANTITATIVOS ---------
        if tipo_filtro == "abertas" and saldo_abertas <= 0:
            continue
        if tipo_filtro == "urgentes" and saldo_urgentes <= 0:
            continue
        if tipo_filtro == "so_urgentes" and not (saldo_abertas == 0 and saldo_urgentes > 0):
            continue
        if total_vagas < min_total:
            continue

        # --------- PODE APROVAR ---------
        pode_aprovar = (
            tem_servico and
            not ja_bloqueado and
            (saldo_abertas > 0 or saldo_urgentes > 0)
        )

        # --------- ADD NA LISTA (AGORA SIM) ---------
        prestadores.append({
            "id": r["id"],
            "nome_fantasia": r["nome_fantasia"],
            "grupo_servico": r["grupo_servico"],
            "praca_cliq": r["praca_cliq"],
            "tem_servico": tem_servico,
            "saldo_abertas": saldo_abertas,
            "saldo_urgentes": saldo_urgentes,
            "total_vagas": total_vagas,
            "pode_aprovar": pode_aprovar,
            "ja_bloqueado": ja_bloqueado,
            "nome_real": r["nome_real"],
            "cnpj": r["cnpj"],
            "situacao_cadastral": r["situacao_cadastral"],
            "estado": r["estado"],
            "regiao": r["regiao"],
            "avaliacao_media": r["avaliacao_media"],
            "data_ultimo_login": r["data_ultimo_login"],
            "celular": r["celular"],
            "email": r["email"],
            "lojas": r["lojas"],
            "areas_primarias": r["areas_primarias"],
            "areas_secundarias": r["areas_secundarias"],
            "status_portal": r["status_portal"],
            "data_bloqueio": data_bloqueio,
        })


        # --------- FILTRO POR SERVIÇO ---------
        if busca_servico:
            if busca_servico not in str(r["grupo_servico"]).upper():
                continue

        # --------- FILTRO POR PRAÇA ---------
        if busca_praca:
            if busca_praca not in str(r["praca_cliq"]).upper():
                continue

    conn.close()

    total_vagas_preenchiveis = sum(p["total_vagas"] for p in prestadores)
    total_prestadores_unicos = len({p["nome_fantasia"] for p in prestadores})
    # Criar listas únicas para dropdown
    lista_servicos = sorted({p["grupo_servico"] for p in prestadores})
    lista_pracas   = sorted({p["praca_cliq"] for p in prestadores})
    
    return render_template(
    "prestadores.html",
    prestadores=prestadores,
    total_vagas_preenchiveis=total_vagas_preenchiveis,
    total_prestadores_unicos=total_prestadores_unicos,
    lista_servicos=lista_servicos,
    lista_pracas=lista_pracas
)

# ------------------ EXPORTAR PRESTADORES ------------------
@app.route("/exportar_prestadores")
def exportar_prestadores():
    tipo_filtro = request.args.get("tipo", "")
    min_total = request.args.get("min_total", "")
    min_total = int(min_total) if min_total.isdigit() else 0

    saldos = calcula_saldos()
    mapa_saldos = {(s["nome_servico"], s["praca"]): s for s in saldos}

    conn = get_db()
    cur = conn.cursor()
    cur.execute("""
        SELECT 
            p.id,
            p.nome_fantasia,
            p.grupo_servico,
            p.praca_cliq,
            d.nome AS nome_real,
            d.cnpj,
            d.situacao_cadastral,
            d.estado,
            d.regiao,
            d.avaliacao_media,
            d.data_ultimo_login,
            d.celular,
            d.email,
            d.lojas,
            d.areas_primarias,
            d.areas_secundarias,
            d.status AS status_portal
        FROM prestadores p
        LEFT JOIN prestador_detalhes d
            ON d.nome_fantasia = p.nome_fantasia
        ORDER BY p.nome_fantasia
    """)
    rows = cur.fetchall()
    conn.close()

    dados_export = []

    for r in rows:
        key = (r["grupo_servico"], r["praca_cliq"])
        serv = mapa_saldos.get(key)

        if serv:
            saldo_abertas = serv["saldo_abertas"]
            saldo_urgentes = serv["saldo_urgentes"]
        else:
            saldo_abertas = 0
            saldo_urgentes = 0

        total_vagas = saldo_abertas + saldo_urgentes

        if tipo_filtro == "abertas" and saldo_abertas <= 0:
            continue
        if tipo_filtro == "urgentes" and saldo_urgentes <= 0:
            continue
        if tipo_filtro == "so_urgentes" and not (saldo_abertas == 0 and saldo_urgentes > 0):
            continue
        if total_vagas < min_total:
            continue

        dados_export.append({
            "Prestador": r["nome_fantasia"],
            "Nome Real": r["nome_real"],
            "CNPJ": r["cnpj"],
            "Serviço": r["grupo_servico"],
            "Praça": r["praca_cliq"],
            "Situação Cadastral": r["situacao_cadastral"],
            "Saldo Abertas": saldo_abertas,
            "Saldo Urgentes": saldo_urgentes,
            "Total Vagas": total_vagas,
            "Telefone": r["celular"],
            "Email": r["email"],
            "Estado": r["estado"],
            "Região": r["regiao"],
            "Último Login": r["data_ultimo_login"],
        })

    df = pd.DataFrame(dados_export)

    temp = tempfile.NamedTemporaryFile(delete=False, suffix=".csv")
    df.to_csv(temp.name, index=False, encoding="utf-8-sig")

    return send_file(
        temp.name,
        as_attachment=True,
        download_name="prestadores_exportados.csv",
        mimetype="text/csv"
    )

@app.route("/cancelar_aprovacao/<int:id>", methods=["POST"])
def cancelar_aprovacao(id):
    conn = get_db()
    cur = conn.cursor()

    # 1) Buscar o registro de bloqueio (aprovado)
    cur.execute("""
        SELECT nome_fantasia, servico, praca
        FROM prestador_bloqueado
        WHERE id = ?
    """, (id,))
    aprovado = cur.fetchone()

    if not aprovado:
        conn.close()
        flash("Registro não encontrado.", "danger")
        return redirect(url_for("aprovados_view"))

    nome   = aprovado["nome_fantasia"]
    servico = aprovado["servico"]
    praca   = aprovado["praca"]

    # 2) Descobrir qual service_id é esse serviço/praça
    cur.execute("""
        SELECT id
        FROM services
        WHERE nome_servico = ? AND praca = ?
    """, (servico, praca))
    s = cur.fetchone()

    if not s:
        conn.close()
        flash("Serviço não encontrado na base.", "danger")
        return redirect(url_for("aprovados_view"))

    service_id = s["id"]

    # 3) Descobrir qual foi o último movimento de aprovação desse prestador
    #    (ABERTA ou URGENTE) para esse service_id
    cur.execute("""
        SELECT tipo
        FROM movimentos
        WHERE service_id = ?
          AND prestador_nome = ?
          AND tipo IN ('ABERTA','URGENTE')
        ORDER BY data DESC, id DESC
        LIMIT 1
    """, (service_id, nome))
    mov = cur.fetchone()

    if mov:
        tipo_vaga = mov["tipo"]   # 'ABERTA' ou 'URGENTE'
    else:
        # fallback: se não achar, vamos assumir ABERTA
        tipo_vaga = "ABERTA"

    now = datetime.now().isoformat(timespec="seconds")

    # 4) Registrar um movimento de compensação com quantidade -1
    cur.execute("""
        INSERT INTO movimentos (service_id, data, tipo, quantidade, observacao, prestador_nome)
        VALUES (?, ?, ?, -1, 'Cancelamento de aprovação', ?)
    """, (service_id, now, tipo_vaga, nome))

    # 5) Atualizar a planilha espelho (voltar 1 vaga)
    if tipo_vaga == "ABERTA":
        delta_abertas = +1
        delta_urgentes = 0
    else:
        delta_abertas = 0
        delta_urgentes = +1

    atualizar_planilha_base(servico, praca, delta_abertas, delta_urgentes)

    # 6) Remover o bloqueio do prestador para esse serviço/praça
    cur.execute("DELETE FROM prestador_bloqueado WHERE id = ?", (id,))

    conn.commit()
    conn.close()

    flash(f"Aprovação de {nome} cancelada e vaga restaurada!", "success")
    return redirect(url_for("aprovados_view"))


@app.route("/cancelar_prestador/<nome>", methods=["POST"])
def cancelar_prestador(nome):
    conn = get_db()
    cur = conn.cursor()

    # Buscar todos os bloqueios do prestador
    cur.execute("""
        SELECT id, servico, praca
        FROM prestador_bloqueado
        WHERE nome_fantasia = ?
    """, (nome,))
    lista = cur.fetchall()

    if not lista:
        flash("Prestador não possui aprovações.", "warning")
        return redirect(url_for("aprovados_view"))

    now = datetime.now().isoformat(timespec="seconds")

    for item in lista:
        servico = item["servico"]
        praca   = item["praca"]

        # Buscar service_id
        cur.execute("""
            SELECT id FROM services WHERE nome_servico = ? AND praca = ?
        """, (servico, praca))
        s = cur.fetchone()
        if not s:
            continue

        service_id = s["id"]

        # Descobrir tipo de vaga usada
        cur.execute("""
            SELECT tipo 
            FROM movimentos
            WHERE prestador_nome = ? AND service_id = ?
            ORDER BY data DESC, id DESC LIMIT 1
        """, (nome, service_id))
        mov = cur.fetchone()

        tipo = mov["tipo"] if mov else "ABERTA"

        # Registrar devolução
        cur.execute("""
            INSERT INTO movimentos (service_id, data, tipo, quantidade, observacao, prestador_nome)
            VALUES (?, ?, ?, -1, 'Cancelamento total do prestador', ?)
        """, (service_id, now, tipo, nome))

        # Atualizar planilha
        if tipo == "ABERTA":
            atualizar_planilha_base(servico, praca, +1, 0)
        else:
            atualizar_planilha_base(servico, praca, 0, +1)

    # Remover todos bloqueios
    cur.execute("DELETE FROM prestador_bloqueado WHERE nome_fantasia = ?", (nome,))

    conn.commit()
    conn.close()

    flash(f"Prestador {nome} removido completamente e vagas restauradas!", "success")
    return redirect(url_for("aprovados_view"))


# ------------------ HISTÓRICO GERAL ------------------
@app.route("/historico")
def historico_geral():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT 
            m.data,
            m.tipo,
            m.quantidade,
            m.observacao,
            m.prestador_nome,
            s.nome_servico,
            s.praca
        FROM movimentos m
        JOIN services s ON s.id = m.service_id
        ORDER BY m.data DESC
    """)
    registros = cur.fetchall()
    conn.close()

    return render_template("historico.html", registros=registros)

@app.route("/aprovados")
def aprovados_view():
    conn = get_db()
    cur = conn.cursor()

    cur.execute("""
        SELECT 
            id,
            nome_fantasia,
            servico,
            praca,
            data_registro
        FROM prestador_bloqueado
        ORDER BY nome_fantasia, servico, praca
    """)
    registros = cur.fetchall()

    prestadores_consolidados = {}

    for r in registros:
        nome = r["nome_fantasia"]

        # Buscar TODOS serviços do prestador
        cur.execute("""
            SELECT grupo_servico, praca_cliq
            FROM prestadores
            WHERE nome_fantasia = ?
        """, (nome,))
        todos_servicos = cur.fetchall()

        total_servicos = len(todos_servicos)

        # Buscar serviços aprovados
        cur.execute("""
            SELECT servico, praca
            FROM prestador_bloqueado
            WHERE nome_fantasia = ?
        """, (nome,))
        aprov = cur.fetchall()

        total_aprovados = len(aprov)

        # Só exibir se TODOS estiverem aprovados
        if total_aprovados != total_servicos:
            continue

        # Criar card consolidado
        if nome not in prestadores_consolidados:

            cur.execute("""
                SELECT cnpj, situacao_cadastral, data_ultimo_login, email, celular
                FROM prestador_detalhes
                WHERE nome_fantasia = ?
            """, (nome,))
            det = cur.fetchone()

            prestadores_consolidados[nome] = {
                "cnpj": det["cnpj"] if det else "-",
                "situacao": det["situacao_cadastral"] if det else "-",
                "ultimo_login": det["data_ultimo_login"] if det else "-",
                "email": det["email"] if det else "-",
                "celular": det["celular"] if det else "-",
                "servicos": []
            }

        prestadores_consolidados[nome]["servicos"].append({
            "id": r["id"],
            "servico": r["servico"],
            "praca": r["praca"],
            "data": r["data_registro"]
        })

    conn.close()

    return render_template(
        "aprovados.html",
        aprovados_por_servico=registros,
        aprovados_consolidados=prestadores_consolidados
    )








# =========================================================
# MIGRAÇÃO: ADICIONAR COLUNA data_registro
# =========================================================
def atualizar_banco():
    conn = get_db()
    cur = conn.cursor()
    try:
        cur.execute("ALTER TABLE prestador_bloqueado ADD COLUMN data_registro TEXT;")
    except:
        pass
    conn.commit()
    conn.close()


# =========================================================
# MAIN
# =========================================================
if __name__ == "__main__":
    init_db_from_csv()
    atualizar_banco()
    app.run()
