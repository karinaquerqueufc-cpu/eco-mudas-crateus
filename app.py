from textwrap import dedent

import csv
from io import StringIO
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from docx import Document
import os
import sqlite3
from datetime import datetime
from io import BytesIO
from urllib.parse import quote

from flask import (
    Flask,
    abort,
    flash,
    g,
    make_response,
    redirect,
    render_template_string,
    request,
    send_file,
    url_for,
)

import qrcode


BASE_DIR = os.path.abspath(os.path.dirname(__file__))
DB_PATH = "viveiro.db"

app = Flask(__name__)
app.config["SECRET_KEY"] = "eco-mudas-crateus-2026"
app.config["DATABASE"] = DB_PATH


BASE_HTML = """
<!doctype html>
<html lang="pt-BR">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width,initial-scale=1">
  <title>{{ title }}</title>
  <style>
    :root{
      --verde:#166534;
      --verde2:#14532d;
      --bg:#f4fbf5;
      --card:#ffffff;
      --borda:#d7ead9;
      --txt:#1f2937;
      --muted:#6b7280;
      --warning:#f59e0b;
      --danger:#b91c1c;
    }
    *{box-sizing:border-box}
    body{
      margin:0;
      font-family:Arial, Helvetica, sans-serif;
      color:var(--txt);
      background:var(--bg);
    }
    header{
      background:linear-gradient(90deg,var(--verde),var(--verde2));
      color:white;
      padding:22px 18px;
    }
    header h1{margin:0;font-size:28px}
    header p{margin:6px 0 0;font-size:14px;opacity:.95}
    nav{
      background:#fff;
      border-bottom:1px solid var(--borda);
      padding:12px 18px;
      display:flex;
      flex-wrap:wrap;
      gap:10px;
    }
    nav a{
      text-decoration:none;
      color:var(--verde2);
      font-weight:700;
      padding:9px 12px;
      border-radius:10px;
    }
    nav a:hover{background:#effaf0}
    .container{
      max-width:1200px;
      margin:24px auto;
      padding:0 16px 40px;
    }
    .card{
      background:var(--card);
      border:1px solid var(--borda);
      border-radius:16px;
      padding:18px;
      margin-bottom:18px;
      box-shadow:0 2px 10px rgba(0,0,0,.04);
    }
    .grid{
      display:grid;
      gap:14px;
      grid-template-columns:repeat(auto-fit,minmax(220px,1fr));
    }
    .metrics .item{
      background:#fbfffb;
      border:1px solid var(--borda);
      border-radius:14px;
      padding:16px;
    }
    .metrics .label{
      color:var(--muted);
      font-size:14px;
      margin-bottom:8px;
      font-weight:700;
    }
    .metrics .value{
      font-size:30px;
      font-weight:700;
      color:var(--verde2);
    }
    h2,h3{color:var(--verde2)}
    table{
      width:100%;
      border-collapse:collapse;
      background:white;
    }
    th,td{
      padding:12px 10px;
      border-bottom:1px solid #edf2ee;
      text-align:left;
      vertical-align:top;
      font-size:14px;
    }
    th{
      background:#f1faf2;
      color:#1f2937;
    }
    label{
      display:block;
      margin-bottom:6px;
      font-weight:700;
      font-size:14px;
    }
    input,select,textarea{
      width:100%;
      border:1px solid #d1d9d2;
      border-radius:10px;
      padding:10px 12px;
      font-size:14px;
      background:white;
    }
    textarea{min-height:100px;resize:vertical}
    .actions{display:flex;gap:10px;flex-wrap:wrap;margin-top:14px}
    .btn{
      border:none;
      background:var(--verde);
      color:white;
      padding:10px 15px;
      border-radius:10px;
      text-decoration:none;
      font-weight:700;
      cursor:pointer;
      display:inline-block;
    }
    .btn:hover{background:var(--verde2)}
    .btn.secondary{
      background:#eff8f0;
      color:var(--verde2);
      border:1px solid var(--borda);
    }
    .btn.warning{background:var(--warning); color:#1f2937}
    .muted{color:var(--muted)}
    .flash{
      background:#eef9ef;
      border:1px solid var(--borda);
      border-radius:12px;
      padding:12px 14px;
      margin-bottom:14px;
      color:var(--verde2);
      font-weight:700;
    }
    .tag{
      display:inline-block;
      padding:6px 9px;
      border-radius:999px;
      background:#eef9ef;
      border:1px solid var(--borda);
      color:var(--verde2);
      font-size:12px;
      font-weight:700;
      margin:0 8px 8px 0;
    }
    .two-col{
      display:grid;
      grid-template-columns:1fr 1fr;
      gap:18px;
    }
    @media (max-width: 800px){
      .two-col{grid-template-columns:1fr}
      .container{padding:0 10px 30px}
    }
    @media print{
      nav, .no-print, .actions{display:none !important}
      body{background:white}
      .container{max-width:100%; margin:0; padding:0}
      .card{box-shadow:none; border:1px solid #ccc}
    }
  </style>
</head>
<body>
  <header>
    <h1>Eco Mudas Crateús</h1>
    <p>Sistema de controle Inteligente do viveiro municipal de Crateús</p>
  </header>

  <nav>
    <a href="{{ url_for('index') }}">Início</a>
    <a href="{{ url_for('listar_especies') }}">Espécies</a>
    <a href="{{ url_for('nova_especie') }}">Cadastrar espécie</a>
    <a href="{{ url_for('nova_entrada') }}">Registrar entrada</a>
    <a href="{{ url_for('nova_saida') }}">Registrar saída</a>
    <a href="{{ url_for('relatorios') }}">Relatórios</a>
    <a href="{{ url_for('listar_beneficiarios_view') }}">Beneficiários</a>
  </nav>

  <div class="container">
    {% with messages = get_flashed_messages() %}
      {% if messages %}
        {% for m in messages %}
          <div class="flash">{{ m }}</div>
        {% endfor %}
      {% endif %}
    {% endwith %}
    {{ content|safe }}
  </div>
</body>
</html>
"""

def render_page(content_template: str, **context):
    content = render_template_string(content_template, **context)
    return render_template_string(BASE_HTML, content=content, **context)


def get_db():
    if "db" not in g:
        g.db = sqlite3.connect(app.config["DATABASE"])
        g.db.row_factory = sqlite3.Row
    return g.db


@app.teardown_appcontext
def close_db(exception=None):
    db = g.pop("db", None)
    if db is not None:
        db.close()


def init_db():
    db = sqlite3.connect(app.config["DATABASE"])
    cursor = db.cursor()

    cursor.executescript("""
    CREATE TABLE IF NOT EXISTS especies (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        codigo TEXT UNIQUE,
        nome_popular TEXT NOT NULL,
        nome_cientifico TEXT,
        familia TEXT,
        categoria TEXT,
        origem TEXT,
        porte TEXT,
        luminosidade TEXT,
        rega TEXT,
        indicacao TEXT,
        beneficios TEXT,
        descricao TEXT,
        status TEXT DEFAULT 'Disponível',
        created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS beneficiarios (
    id INTEGER PRIMARY KEY AUTOINCREMENT,
    nome TEXT NOT NULL,
    cpf TEXT,
    telefone TEXT,
    instituicao TEXT,
    localidade TEXT,
    observacoes TEXT,
    created_at TEXT NOT NULL
    );

    CREATE TABLE IF NOT EXISTS entradas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        especie_id INTEGER NOT NULL,
        data_entrada TEXT NOT NULL,
        quantidade INTEGER NOT NULL,
        origem TEXT,
        lote TEXT,
        responsavel TEXT,
        observacoes TEXT,
        FOREIGN KEY (especie_id) REFERENCES especies(id)
    );

    CREATE TABLE IF NOT EXISTS saidas (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        especie_id INTEGER NOT NULL,
        beneficiario_id INTEGER,
        data_saida TEXT NOT NULL,
        quantidade INTEGER NOT NULL,
        finalidade TEXT,
        evento_nome TEXT,
        projeto_arboriza TEXT,
        responsavel TEXT,
        observacoes TEXT,
        FOREIGN KEY (especie_id) REFERENCES especies(id),
        FOREIGN KEY (beneficiario_id) REFERENCES beneficiarios(id)
    );
    """)
    db.commit()

    cols = [r[1] for r in cursor.execute("PRAGMA table_info(especies)").fetchall()]
    required = {
        "codigo": "TEXT",
        "familia": "TEXT",
        "origem": "TEXT",
        "porte": "TEXT",
        "luminosidade": "TEXT",
        "rega": "TEXT",
        "indicacao": "TEXT",
        "beneficios": "TEXT",
        "descricao": "TEXT",
        "status": "TEXT DEFAULT 'Disponível'",
        "created_at": "TEXT",
    }
    for col, col_type in required.items():
        if col not in cols:
            cursor.execute(f"ALTER TABLE especies ADD COLUMN {col} {col_type}")
    db.commit()

    especies = cursor.execute("SELECT id, nome_popular, codigo, created_at FROM especies").fetchall()
    for row in especies:
        codigo = row[2]
        created_at = row[3]
        updates = []
        params = []
        if not codigo:
            base = "".join(c for c in (row[1] or "ESP").upper() if c.isalnum())[:3] or "ESP"
            codigo = f"{base}-{row[0]:03d}"
            updates.append("codigo = ?")
            params.append(codigo)
        if not created_at:
            updates.append("created_at = ?")
            params.append(datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
        if updates:
            params.append(row[0])
            cursor.execute(f"UPDATE especies SET {', '.join(updates)} WHERE id = ?", params)

    db.commit()
    db.close()


def gerar_codigo_especie(nome_popular: str) -> str:
    db = get_db()
    base = "".join(c for c in nome_popular.upper() if c.isalnum())[:3] or "ESP"
    ultimo = db.execute("SELECT id FROM especies ORDER BY id DESC LIMIT 1").fetchone()
    prox = 1 if not ultimo else int(ultimo["id"]) + 1
    return f"{base}-{prox:03d}"


def soma_entradas(especie_id: int) -> int:
    db = get_db()
    row = db.execute(
        "SELECT COALESCE(SUM(quantidade), 0) AS total FROM entradas WHERE especie_id = ?",
        (especie_id,),
    ).fetchone()
    return int(row["total"])


def soma_saidas(especie_id: int) -> int:
    db = get_db()
    row = db.execute(
        "SELECT COALESCE(SUM(quantidade), 0) AS total FROM saidas WHERE especie_id = ?",
        (especie_id,),
    ).fetchone()
    return int(row["total"])


def estoque_especie(especie_id: int) -> int:
    return soma_entradas(especie_id) - soma_saidas(especie_id)


def especies_com_estoque():
    db = get_db()
    especies = db.execute("SELECT * FROM especies ORDER BY nome_popular").fetchall()
    lista = []
    for e in especies:
        item = dict(e)
        item["estoque"] = estoque_especie(e["id"])
        lista.append(item)
    return lista
def buscar_saidas_filtradas(data_inicio="", data_fim=""):
    db = get_db()

    filtro_sql = ""
    params = []

    if data_inicio and data_fim:
        filtro_sql = "WHERE s.data_saida BETWEEN ? AND ?"
        params = [data_inicio, data_fim]
    elif data_inicio:
        filtro_sql = "WHERE s.data_saida >= ?"
        params = [data_inicio]
    elif data_fim:
        filtro_sql = "WHERE s.data_saida <= ?"
        params = [data_fim]

    return db.execute(f"""
        SELECT
            e.nome_popular,
            s.data_saida,
            s.quantidade,
            b.nome AS beneficiario,
            s.evento_nome,
            s.projeto_arboriza
        FROM saidas s
        JOIN especies e ON e.id = s.especie_id
        LEFT JOIN beneficiarios b ON b.id = s.beneficiario_id
        {filtro_sql}
        ORDER BY s.data_saida DESC
    """, params).fetchall()

def listar_beneficiarios():
    db = get_db()
    return db.execute("SELECT * FROM beneficiarios ORDER BY nome").fetchall()

@app.route("/")
def index():
    db = get_db()
    total_especies = db.execute("SELECT COUNT(*) AS total FROM especies").fetchone()["total"]
    total_entradas = db.execute("SELECT COALESCE(SUM(quantidade),0) AS total FROM entradas").fetchone()["total"]
    total_saidas = db.execute("SELECT COALESCE(SUM(quantidade),0) AS total FROM saidas").fetchone()["total"]
    estoque_total = int(total_entradas) - int(total_saidas)

    especies = especies_com_estoque()
    baixo = [e for e in especies if e["estoque"] <= 5]
    recentes = db.execute("""
    SELECT
        s.data_saida,
        s.quantidade,
        b.nome AS beneficiario,
        e.nome_popular
    FROM saidas s
    JOIN especies e ON e.id = s.especie_id
    LEFT JOIN beneficiarios b ON b.id = s.beneficiario_id
    ORDER BY s.id DESC
    LIMIT 8
    """).fetchall()

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Painel geral do viveiro</h2>
      <div class="grid metrics">
        <div class="item"><div class="label">Espécies cadastradas</div><div class="value">{{ total_especies }}</div></div>
        <div class="item"><div class="label">Mudas registradas em entrada</div><div class="value">{{ total_entradas }}</div></div>
        <div class="item"><div class="label">Mudas registradas em saída</div><div class="value">{{ total_saidas }}</div></div>
        <div class="item"><div class="label">Estoque atual</div><div class="value">{{ estoque_total }}</div></div>
      </div>
    </div>

    <div class="two-col">
      <div class="card">
        <h3 style="margin-top:0;">Alerta de estoque baixo</h3>
        {% if baixo %}
          <table>
            <thead><tr><th>Código</th><th>Espécie</th><th>Estoque</th></tr></thead>
            <tbody>
            {% for e in baixo %}
              <tr>
                <td>{{ e.codigo }}</td>
                <td>{{ e.nome_popular }}</td>
                <td>{{ e.estoque }}</td>
              </tr>
            {% endfor %}
            </tbody>
          </table>
        {% else %}
          <p class="muted">Nenhuma espécie em alerta no momento.</p>
        {% endif %}
      </div>

      <div class="card">
        <h3 style="margin-top:0;">Últimas saídas registradas</h3>
        {% if recentes %}
          <table>
            <thead><tr><th>Data</th><th>Espécie</th><th>Qtd.</th><th>Beneficiário</th></tr></thead>
            <tbody>
            {% for r in recentes %}
              <tr>
                <td>{{ r.data_saida }}</td>
                <td>{{ r.nome_popular }}</td>
                <td>{{ r.quantidade }}</td>
                <td>{{ r.beneficiario or '-' }}</td>
              </tr>
            {% endfor %}
            </tbody>
          </table>
        {% else %}
          <p class="muted">Ainda não há saídas cadastradas.</p>
        {% endif %}
      </div>
    </div>
    """
    return render_page(
        content,
        title="Início",
        total_especies=total_especies,
        total_entradas=total_entradas,
        total_saidas=total_saidas,
        estoque_total=estoque_total,
        baixo=baixo,
        recentes=recentes,
    )


@app.route("/especies")
def listar_especies():
    q = request.args.get("q", "").strip().lower()
    especies = especies_com_estoque()

    if q:
        especies = [
            e for e in especies
            if q in (e["nome_popular"] or "").lower()
            or q in (e["nome_cientifico"] or "").lower()
            or q in (e["codigo"] or "").lower()
            or q in (e["categoria"] or "").lower()
        ]

    content = """
    <div class="card">
      <div style="display:flex;justify-content:space-between;align-items:end;gap:12px;flex-wrap:wrap;">
        <div>
          <h2 style="margin:0 0 6px;">Espécies cadastradas</h2>
          <p class="muted" style="margin:0;">Cadastre, consulte, edite e gere QR Code das mudas.</p>
        </div>
        <a class="btn" href="{{ url_for('nova_especie') }}">+ Nova espécie</a>
      </div>

      <form method="get" style="margin-top:16px;">
        <div class="grid" style="grid-template-columns:1fr 160px;">
          <div>
            <label>Buscar</label>
            <input type="text" name="q" value="{{ q_original }}" placeholder="Nome, código, categoria...">
          </div>
          <div class="actions" style="align-items:end;">
            <button class="btn" type="submit">Pesquisar</button>
          </div>
        </div>
      </form>
    </div>

    <div class="card">
      {% if especies %}
      <table>
        <thead>
          <tr>
            <th>Código</th>
            <th>Espécie</th>
            <th>Nome científico</th>
            <th>Categoria</th>
            <th>Estoque</th>
            <th>Status</th>
            <th>Ações</th>
          </tr>
        </thead>
        <tbody>
          {% for e in especies %}
          <tr>
            <td>{{ e.codigo }}</td>
            <td><strong>{{ e.nome_popular }}</strong></td>
            <td>{{ e.nome_cientifico or '-' }}</td>
            <td>{{ e.categoria or '-' }}</td>
            <td>{{ e.estoque }}</td>
            <td>{{ e.status or '-' }}</td>
            <td>
              <a class="btn secondary" href="{{ url_for('detalhe_especie', especie_id=e.id) }}">Ver</a>
              <a class="btn secondary" href="{{ url_for('editar_especie', especie_id=e.id) }}">Editar</a>
              <form method="post" action="{{ url_for('excluir_especie', especie_id=e.id) }}" style="display:inline;" onsubmit="return confirm('Deseja realmente excluir esta espécie?');">
  <button type="submit" class="btn" style="background:#b91c1c;">Excluir</button>
</form>
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
      {% else %}
        <p class="muted">Nenhuma espécie encontrada.</p>
      {% endif %}
    </div>
    """
    return render_page(
        content,
        title="Espécies",
        especies=especies,
        q_original=request.args.get("q", "")
    )
@app.route("/beneficiarios")
def listar_beneficiarios_view():
    beneficiarios = listar_beneficiarios()

    content = """
    <div class="card">
      <div style="display:flex;justify-content:space-between;align-items:end;gap:12px;flex-wrap:wrap;">
        <div>
          <h2 style="margin:0 0 6px;">Beneficiários cadastrados</h2>
          <p class="muted" style="margin:0;">Pessoas ou instituições que recebem mudas.</p>
        </div>
        <a class="btn" href="{{ url_for('novo_beneficiario') }}">+ Novo beneficiário</a>
      </div>
    </div>

    <div class="card">
      {% if beneficiarios %}
      <table>
        <thead>
          <tr>
            <th>Nome</th>
            <th>CPF</th>
            <th>Telefone</th>
            <th>Instituição</th>
            <th>Localidade</th>
            <th>Ações</th>
          </tr>
        </thead>
        <tbody>
          {% for b in beneficiarios %}
          <tr>
            <td>{{ b.nome }}</td>
            <td>{{ b.cpf or '-' }}</td>
            <td>{{ b.telefone or '-' }}</td>
            <td>{{ b.instituicao or '-' }}</td>
            <td>{{ b.localidade or '-' }}</td>
            <td>
  <form method="post" action="{{ url_for('excluir_beneficiario', beneficiario_id=b.id) }}" style="display:inline;" onsubmit="return confirm('Deseja realmente excluir este beneficiário?');">
    <button type="submit" class="btn" style="background:#b91c1c;">Excluir</button>
  </form>
</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
      {% else %}
      <p class="muted">Nenhum beneficiário cadastrado.</p>
      {% endif %}
    </div>
    """
    return render_page(content, title="Beneficiários", beneficiarios=beneficiarios)


@app.route("/beneficiarios/novo", methods=["GET", "POST"])
def novo_beneficiario():
    if request.method == "POST":
        nome = request.form.get("nome", "").strip()
        if not nome:
            flash("Informe o nome do beneficiário.")
            return redirect(url_for("novo_beneficiario"))

        db = get_db()
        db.execute("""
            INSERT INTO beneficiarios (
                nome, cpf, telefone, instituicao, localidade, observacoes, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?)
        """, (
            nome,
            request.form.get("cpf", "").strip(),
            request.form.get("telefone", "").strip(),
            request.form.get("instituicao", "").strip(),
            request.form.get("localidade", "").strip(),
            request.form.get("observacoes", "").strip(),
            datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        ))
        db.commit()
        flash("Beneficiário cadastrado com sucesso.")
        return redirect(url_for("listar_beneficiarios_view"))

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Cadastrar beneficiário</h2>
      <form method="post">
        <div class="grid">
          <div>
            <label>Nome *</label>
            <input type="text" name="nome" required>
          </div>
          <div>
            <label>CPF</label>
            <input type="text" name="cpf">
          </div>
          <div>
            <label>Telefone</label>
            <input type="text" name="telefone">
          </div>
          <div>
            <label>Instituição</label>
            <input type="text" name="instituicao">
          </div>
          <div>
            <label>Localidade</label>
            <input type="text" name="localidade">
          </div>
          <div style="grid-column:1 / -1;">
            <label>Observações</label>
            <textarea name="observacoes"></textarea>
          </div>
        </div>
        <div class="actions">
          <button class="btn" type="submit">Salvar beneficiário</button>
        </div>
      </form>
    </div>
    """

    return render_page(content, title="Novo beneficiário")
    
@app.route("/beneficiarios/<int:beneficiario_id>/excluir", methods=["POST"])
def excluir_beneficiario(beneficiario_id):
    db = get_db()

    saidas = db.execute(
        "SELECT COUNT(*) AS total FROM saidas WHERE beneficiario_id = ?",
        (beneficiario_id,)
    ).fetchone()["total"]

    if saidas > 0:
        flash("Não é possível excluir o beneficiário porque ele possui saídas registradas.")
        return redirect(url_for("listar_beneficiarios_view"))

    db.execute("DELETE FROM beneficiarios WHERE id = ?", (beneficiario_id,))
    db.commit()
    flash("Beneficiário excluído com sucesso.")
    return redirect(url_for("listar_beneficiarios_view"))

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Cadastrar beneficiário</h2>
      <form method="post">
        <div class="grid">
          <div>
            <label>Nome *</label>
            <input type="text" name="nome" required>
          </div>
          <div>
            <label>CPF</label>
            <input type="text" name="cpf">
          </div>
          <div>
            <label>Telefone</label>
            <input type="text" name="telefone">
          </div>
          <div>
            <label>Instituição</label>
            <input type="text" name="instituicao">
          </div>
          <div>
            <label>Localidade</label>
            <input type="text" name="localidade">
          </div>
          <div style="grid-column:1 / -1;">
            <label>Observações</label>
            <textarea name="observacoes"></textarea>
          </div>
        </div>
        <div class="actions">
          <button class="btn" type="submit">Salvar beneficiário</button>
        </div>
      </form>
    </div>
    """
    return render_page(content, title="Novo beneficiário")
    content = """
    <div class="card">
      <div style="display:flex;justify-content:space-between;align-items:end;gap:12px;flex-wrap:wrap;">
        <div>
          <h2 style="margin:0 0 6px;">Espécies cadastradas</h2>
          <p class="muted" style="margin:0;">Cadastre, consulte, edite e gere QR Code das mudas.</p>
        </div>
        <a class="btn" href="{{ url_for('nova_especie') }}">+ Nova espécie</a>
      </div>

      <form method="get" style="margin-top:16px;">
        <div class="grid" style="grid-template-columns:1fr 160px;">
          <div>
            <label>Buscar</label>
            <input type="text" name="q" value="{{ q_original }}" placeholder="Nome, código, categoria...">
          </div>
          <div class="actions" style="align-items:end;">
            <button class="btn" type="submit">Pesquisar</button>
          </div>
        </div>
      </form>
    </div>

    <div class="card">
      {% if especies %}
      <table>
        <thead>
          <tr>
            <th>Código</th>
            <th>Espécie</th>
            <th>Nome científico</th>
            <th>Categoria</th>
            <th>Estoque</th>
            <th>Status</th>
            <th>Ações</th>
          </tr>
        </thead>
        <tbody>
          {% for e in especies %}
          <tr>
            <td>{{ e.codigo }}</td>
            <td><strong>{{ e.nome_popular }}</strong></td>
            <td>{{ e.nome_cientifico or '-' }}</td>
            <td>{{ e.categoria or '-' }}</td>
            <td>{{ e.estoque }}</td>
            <td>{{ e.status or '-' }}</td>
            <td>
              <a class="btn secondary" href="{{ url_for('detalhe_especie', especie_id=e.id) }}">Ver</a>
              <a class="btn secondary" href="{{ url_for('editar_especie', especie_id=e.id) }}">Editar</a>
            </td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
      {% else %}
        <p class="muted">Nenhuma espécie encontrada.</p>
      {% endif %}
    </div>
    """
    return render_page(content, title="Espécies", especies=especies, q_original=request.args.get("q", ""))


@app.route("/especies/nova", methods=["GET", "POST"])
def nova_especie():
    if request.method == "POST":
        nome_popular = request.form.get("nome_popular", "").strip()
        if not nome_popular:
            flash("Informe o nome popular da espécie.")
            return redirect(url_for("nova_especie"))

        db = get_db()
        codigo = gerar_codigo_especie(nome_popular)

        db.execute("""
            INSERT INTO especies (
                codigo, nome_popular, nome_cientifico, familia, categoria, origem,
                porte, luminosidade, rega, indicacao, beneficios, descricao, status, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            codigo,
            nome_popular,
            request.form.get("nome_cientifico", "").strip(),
            request.form.get("familia", "").strip(),
            request.form.get("categoria", "").strip(),
            request.form.get("origem", "").strip(),
            request.form.get("porte", "").strip(),
            request.form.get("luminosidade", "").strip(),
            request.form.get("rega", "").strip(),
            request.form.get("indicacao", "").strip(),
            request.form.get("beneficios", "").strip(),
            request.form.get("descricao", "").strip(),
            request.form.get("status", "Disponível").strip() or "Disponível",
            datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        ))
        db.commit()
        flash(f"Espécie cadastrada com sucesso. Código: {codigo}")
        return redirect(url_for("listar_especies"))

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Cadastrar espécie</h2>
      <form method="post">
        <div class="grid">
          <div>
            <label>Nome popular *</label>
            <input type="text" name="nome_popular" required>
          </div>
          <div>
            <label>Nome científico</label>
            <input type="text" name="nome_cientifico">
          </div>
          <div>
            <label>Família botânica</label>
            <input type="text" name="familia">
          </div>
          <div>
            <label>Categoria</label>
            <select name="categoria">
              <option value="">Selecione</option>
              <option>Nativa</option>
              <option>Frutífera</option>
              <option>Ornamental</option>
              <option>Medicinal</option>
              <option>Arborização urbana</option>
              <option>Recuperação ambiental</option>
            </select>
          </div>
          <div>
            <label>Origem</label>
            <input type="text" name="origem" placeholder="Produção própria, doação, aquisição...">
          </div>
          <div>
            <label>Porte</label>
            <input type="text" name="porte" placeholder="Pequeno, médio, grande">
          </div>
          <div>
            <label>Luminosidade</label>
            <input type="text" name="luminosidade" placeholder="Sol pleno, meia sombra...">
          </div>
          <div>
            <label>Rega</label>
            <input type="text" name="rega" placeholder="Diária, moderada, 3x por semana...">
          </div>
          <div>
            <label>Status</label>
            <select name="status">
              <option>Disponível</option>
              <option>Indisponível</option>
            </select>
          </div>
          <div style="grid-column:1 / -1;">
            <label>Indicação de plantio</label>
            <textarea name="indicacao"></textarea>
          </div>
          <div style="grid-column:1 / -1;">
            <label>Benefícios ambientais</label>
            <textarea name="beneficios"></textarea>
          </div>
          <div style="grid-column:1 / -1;">
            <label>Descrição / observações</label>
            <textarea name="descricao"></textarea>
          </div>
        </div>
        <div class="actions">
          <button class="btn" type="submit">Salvar espécie</button>
          <a class="btn secondary" href="{{ url_for('listar_especies') }}">Cancelar</a>
        </div>
      </form>
    </div>
    """
    return render_page(content, title="Nova espécie")


@app.route("/especies/<int:especie_id>")
def detalhe_especie(especie_id):
    db = get_db()
    especie = db.execute("SELECT * FROM especies WHERE id = ?", (especie_id,)).fetchone()
    if not especie:
        abort(404)

    estoque = estoque_especie(especie_id)
    entradas = db.execute("""
        SELECT * FROM entradas
        WHERE especie_id = ?
        ORDER BY id DESC LIMIT 10
    """, (especie_id,)).fetchall()

    saidas = db.execute("""
        SELECT * FROM saidas
        WHERE especie_id = ?
        ORDER BY id DESC LIMIT 10
    """, (especie_id,)).fetchall()

    content = """
    <div class="card">
      <div style="display:flex;justify-content:space-between;gap:12px;flex-wrap:wrap;">
        <div>
          <h2 style="margin:0;">{{ especie.nome_popular }}</h2>
          <p class="muted" style="margin:6px 0 10px;">{{ especie.nome_cientifico or '-' }}</p>
          <span class="tag">Código: {{ especie.codigo }}</span>
          <span class="tag">Estoque atual: {{ estoque }}</span>
          <span class="tag">Status: {{ especie.status or '-' }}</span>
        </div>
        <div class="actions no-print">
          <a class="btn secondary" href="{{ url_for('editar_especie', especie_id=especie.id) }}">Editar</a>
          <a class="btn secondary" target="_blank" href="{{ url_for('pagina_publica_especie', especie_id=especie.id) }}">Ficha pública</a>
          <a class="btn" target="_blank" href="{{ url_for('qr_code_especie', especie_id=especie.id) }}">QR Code</a>
          <a class="btn warning" target="_blank" href="{{ url_for('imprimir_etiqueta', especie_id=especie.id) }}">Etiqueta</a>
        </div>
      </div>
    </div>

    <div class="two-col">
      <div class="card">
        <h3 style="margin-top:0;">Dados da espécie</h3>
        <p><strong>Família:</strong> {{ especie.familia or '-' }}</p>
        <p><strong>Categoria:</strong> {{ especie.categoria or '-' }}</p>
        <p><strong>Origem:</strong> {{ especie.origem or '-' }}</p>
        <p><strong>Porte:</strong> {{ especie.porte or '-' }}</p>
        <p><strong>Luminosidade:</strong> {{ especie.luminosidade or '-' }}</p>
        <p><strong>Rega:</strong> {{ especie.rega or '-' }}</p>
        <p><strong>Indicação:</strong> {{ especie.indicacao or '-' }}</p>
        <p><strong>Benefícios:</strong> {{ especie.beneficios or '-' }}</p>
        <p><strong>Descrição:</strong> {{ especie.descricao or '-' }}</p>
      </div>

      <div class="card">
        <h3 style="margin-top:0;">Identificação digital</h3>
        <p>Este QR Code abre a ficha pública da espécie para identificação e consulta.</p>
        <img src="{{ url_for('qr_code_especie', especie_id=especie.id) }}" alt="QR Code" style="max-width:220px;border:1px solid #ddd;padding:10px;border-radius:12px;background:#fff;">
        <p style="margin-top:12px;"><strong>Link público:</strong><br>
        <a target="_blank" href="{{ url_for('pagina_publica_especie', especie_id=especie.id) }}">{{ url_for('pagina_publica_especie', especie_id=especie.id, _external=True) }}</a></p>
      </div>
    </div>

    <div class="card">
      <h3 style="margin-top:0;">Últimas entradas</h3>
      {% if entradas %}
      <table>
        <thead><tr><th>Data</th><th>Qtd.</th><th>Origem</th><th>Lote</th><th>Responsável</th></tr></thead>
        <tbody>
        {% for i in entradas %}
          <tr>
            <td>{{ i.data_entrada }}</td>
            <td>{{ i.quantidade }}</td>
            <td>{{ i.origem or '-' }}</td>
            <td>{{ i.lote or '-' }}</td>
            <td>{{ i.responsavel or '-' }}</td>
          </tr>
        {% endfor %}
        </tbody>
      </table>
      {% else %}
      <p class="muted">Nenhuma entrada registrada para esta espécie.</p>
      {% endif %}
    </div>

    <div class="card">
      <h3 style="margin-top:0;">Últimas saídas</h3>
      {% if saidas %}
      <table>
        <div class="card">
  {% if saidas %}
  <table>
    <thead>
      <tr>
        <th>Data</th>
        <th>Espécie</th>
        <th>Qtd.</th>
        <th>Beneficiário</th>
        <th>Evento</th>
        <th>Arboriza Crateús</th>
      </tr>
    </thead>
    <tbody>
      {% for s in saidas %}
      <tr>
        <td>{{ s.data_saida }}</td>
        <td>{{ s.nome_popular }}</td>
        <td>{{ s.quantidade }}</td>
        <td>{{ s.beneficiario or '-' }}</td>
        <td>{{ s.evento_nome or '-' }}</td>
        <td>{{ s.projeto_arboriza or 'Não' }}</td>
      </tr>
      {% endfor %}
    </tbody>
  </table>
  {% else %}
  <p class="muted">Nenhuma saída registrada.</p>
  {% endif %}
</div>
      </table>
      {% else %}
      <p class="muted">Nenhuma saída registrada para esta espécie.</p>
      {% endif %}
    </div>
    """
    return render_page(content, title=especie["nome_popular"], especie=especie, estoque=estoque, entradas=entradas, saidas=saidas)


@app.route("/especies/<int:especie_id>/editar", methods=["GET", "POST"])
def editar_especie(especie_id):
    db = get_db()
    especie = db.execute("SELECT * FROM especies WHERE id = ?", (especie_id,)).fetchone()
    if not especie:
        abort(404)

    if request.method == "POST":
        nome_popular = request.form.get("nome_popular", "").strip()
        if not nome_popular:
            flash("Informe o nome popular da espécie.")
            return redirect(url_for("editar_especie", especie_id=especie_id))

        db.execute("""
            UPDATE especies SET
                nome_popular = ?, nome_cientifico = ?, familia = ?, categoria = ?,
                origem = ?, porte = ?, luminosidade = ?, rega = ?, indicacao = ?,
                beneficios = ?, descricao = ?, status = ?
            WHERE id = ?
        """, (
            nome_popular,
            request.form.get("nome_cientifico", "").strip(),
            request.form.get("familia", "").strip(),
            request.form.get("categoria", "").strip(),
            request.form.get("origem", "").strip(),
            request.form.get("porte", "").strip(),
            request.form.get("luminosidade", "").strip(),
            request.form.get("rega", "").strip(),
            request.form.get("indicacao", "").strip(),
            request.form.get("beneficios", "").strip(),
            request.form.get("descricao", "").strip(),
            request.form.get("status", "Disponível").strip() or "Disponível",
            especie_id,
        ))
        db.commit()
        flash("Espécie atualizada com sucesso.")
        return redirect(url_for("detalhe_especie", especie_id=especie_id))
@app.route("/especies/<int:especie_id>/excluir", methods=["POST"])
def excluir_especie(especie_id):
    db = get_db()

    entradas = db.execute(
        "SELECT COUNT(*) AS total FROM entradas WHERE especie_id = ?",
        (especie_id,)
    ).fetchone()["total"]

    saidas = db.execute(
        "SELECT COUNT(*) AS total FROM saidas WHERE especie_id = ?",
        (especie_id,)
    ).fetchone()["total"]

    if entradas > 0 or saidas > 0:
        flash("Não é possível excluir a espécie porque ela possui entradas ou saídas registradas.")
        return redirect(url_for("listar_especies"))

    db.execute("DELETE FROM especies WHERE id = ?", (especie_id,))
    db.commit()
    flash("Espécie excluída com sucesso.")
    return redirect(url_for("listar_especies"))

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Editar espécie</h2>
      <form method="post">
        <div class="grid">
          <div>
            <label>Código</label>
            <input type="text" value="{{ especie.codigo }}" disabled>
          </div>
          <div>
            <label>Nome popular *</label>
            <input type="text" name="nome_popular" value="{{ especie.nome_popular }}" required>
          </div>
          <div>
            <label>Nome científico</label>
            <input type="text" name="nome_cientifico" value="{{ especie.nome_cientifico or '' }}">
          </div>
          <div>
            <label>Família botânica</label>
            <input type="text" name="familia" value="{{ especie.familia or '' }}">
          </div>
          <div>
            <label>Categoria</label>
            <input
	          <div>
            <label>Categoria</label>
            <input type="text" name="categoria" value="{{ especie.categoria or '' }}">
          </div>
          <div>
            <label>Origem</label>
            <input type="text" name="origem" value="{{ especie.origem or '' }}">
          </div>
          <div>
            <label>Porte</label>
            <input type="text" name="porte" value="{{ especie.porte or '' }}">
          </div>
          <div>
            <label>Luminosidade</label>
            <input type="text" name="luminosidade" value="{{ especie.luminosidade or '' }}">
          </div>
          <div>
            <label>Rega</label>
            <input type="text" name="rega" value="{{ especie.rega or '' }}">
          </div>
          <div>
            <label>Status</label>
            <select name="status">
              <option value="Disponível" {% if especie.status == 'Disponível' %}selected{% endif %}>Disponível</option>
              <option value="Indisponível" {% if especie.status == 'Indisponível' %}selected{% endif %}>Indisponível</option>
            </select>
          </div>
          <div style="grid-column:1 / -1;">
            <label>Indicação de plantio</label>
            <textarea name="indicacao">{{ especie.indicacao or '' }}</textarea>
          </div>
          <div style="grid-column:1 / -1;">
            <label>Benefícios ambientais</label>
            <textarea name="beneficios">{{ especie.beneficios or '' }}</textarea>
          </div>
          <div style="grid-column:1 / -1;">
            <label>Descrição</label>
            <textarea name="descricao">{{ especie.descricao or '' }}</textarea>
          </div>
        </div>

        <div class="actions">
          <button class="btn" type="submit">Salvar</button>
          <a class="btn secondary" href="{{ url_for('listar_especies') }}">Cancelar</a>
        </div>
      </form>
    </div>
    """
    return render_page(content, title="Editar espécie", especie=especie)


# =========================
# ENTRADAS
# =========================
@app.route("/entradas/nova", methods=["GET", "POST"])
def nova_entrada():
    db = get_db()
    especies = db.execute("SELECT id, nome_popular, codigo FROM especies").fetchall()

    if request.method == "POST":
        db.execute("""
            INSERT INTO entradas (especie_id, data_entrada, quantidade, origem, responsavel)
            VALUES (?, ?, ?, ?, ?)
        """, (
            request.form["especie_id"],
            request.form["data_entrada"],
            request.form["quantidade"],
            request.form.get("origem"),
            request.form.get("responsavel")
        ))
        db.commit()
        flash("Entrada registrada com sucesso!")
        return redirect(url_for("index"))

    content = """
    <div class="card">
      <h2>Nova entrada</h2>
      <form method="post">
        <label>Espécie</label>
        <select name="especie_id">
          {% for e in especies %}
            <option value="{{ e.id }}">{{ e.nome_popular }} ({{ e.codigo }})</option>
          {% endfor %}
        </select>

        <label>Data</label>
        <input type="date" name="data_entrada">

        <label>Quantidade</label>
        <input type="number" name="quantidade">

        <label>Origem</label>
        <input type="text" name="origem">

        <label>Responsável</label>
        <input type="text" name="responsavel">

        <button class="btn">Salvar</button>
      </form>
    </div>
    """
    return render_page(content, title="Entrada", especies=especies)


# =========================
# SAÍDAS
# =========================
@app.route("/saidas/nova", methods=["GET", "POST"])
def nova_saida():
    especies = especies_com_estoque()
    beneficiarios = listar_beneficiarios()

    if request.method == "POST":
        db = get_db()
        especie_id = request.form.get("especie_id", type=int)
        beneficiario_id = request.form.get("beneficiario_id", type=int)
        quantidade = request.form.get("quantidade", type=int)
        data_saida = request.form.get("data_saida", "").strip()

        if not especie_id or not quantidade or quantidade <= 0 or not data_saida:
            flash("Preencha espécie, quantidade e data corretamente.")
            return redirect(url_for("nova_saida"))

        saldo = estoque_especie(especie_id)
        if quantidade > saldo:
            flash(f"Estoque insuficiente. Saldo atual: {saldo} muda(s).")
            return redirect(url_for("nova_saida"))

        evento = request.form.get("evento", "").strip()
        evento_nome = request.form.get("evento_nome", "").strip()
        projeto_arboriza = request.form.get("projeto_arboriza", "Não").strip()

        if evento == "Sim" and not evento_nome:
            flash("Informe o nome do evento.")
            return redirect(url_for("nova_saida"))

        db.execute("""
            INSERT INTO saidas (
                especie_id, beneficiario_id, data_saida, quantidade,
                finalidade, evento_nome, projeto_arboriza, responsavel, observacoes
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        """, (
            especie_id,
            beneficiario_id if beneficiario_id else None,
            data_saida,
            quantidade,
            request.form.get("finalidade", "").strip(),
            evento_nome if evento == "Sim" else "",
            projeto_arboriza,
            request.form.get("responsavel", "").strip(),
            request.form.get("observacoes", "").strip(),
        ))
        db.commit()
        flash("Saída registrada com sucesso.")
        return redirect(url_for("index"))

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Registrar saída / doação</h2>
      {% if not especies %}
        <p class="muted">Cadastre e registre entradas antes de lançar saídas.</p>
      {% else %}
      <form method="post">
        <div class="grid">
          <div>
            <label>Espécie *</label>
            <select name="especie_id" required>
              <option value="">Selecione</option>
              {% for e in especies %}
                <option value="{{ e.id }}">{{ e.nome_popular }} ({{ e.codigo }}) - estoque: {{ e.estoque }}</option>
              {% endfor %}
            </select>
          </div>

          <div>
            <label>Beneficiário</label>
            <select name="beneficiario_id">
              <option value="">Selecione</option>
              {% for b in beneficiarios %}
                <option value="{{ b.id }}">{{ b.nome }}{% if b.cpf %} - {{ b.cpf }}{% endif %}</option>
              {% endfor %}
            </select>
          </div>

          <div>
            <label>Quantidade *</label>
            <input type="number" name="quantidade" min="1" required>
          </div>

          <div>
            <label>Data da saída *</label>
            <input type="date" name="data_saida" required>
          </div>

          <div>
            <label>Finalidade</label>
            <input type="text" name="finalidade" placeholder="Arborização, recuperação, doação...">
          </div>

          <div>
            <label>É para evento?</label>
            <select name="evento">
              <option value="Não">Não</option>
              <option value="Sim">Sim</option>
            </select>
          </div>

          <div>
            <label>Nome do evento</label>
            <input type="text" name="evento_nome" placeholder="Informe o evento, se houver">
          </div>

          <div>
            <label>Projeto Arboriza Crateús?</label>
            <select name="projeto_arboriza">
              <option value="Não">Não</option>
              <option value="Sim">Sim</option>
            </select>
          </div>

          <div>
            <label>Responsável</label>
            <input type="text" name="responsavel">
          </div>

          <div style="grid-column:1 / -1;">
            <label>Observações</label>
            <textarea name="observacoes"></textarea>
          </div>
        </div>

        <div class="actions">
          <button class="btn" type="submit">Salvar saída</button>
          <a class="btn secondary" href="{{ url_for('novo_beneficiario') }}">Cadastrar novo beneficiário</a>
        </div>
      </form>
      {% endif %}
    </div>
    """

    return render_page(
        content,
        title="Nova saída",
        especies=especies,
        beneficiarios=beneficiarios
    )
    
@app.route("/saidas/<int:saida_id>/excluir", methods=["POST"])
def excluir_saida(saida_id):
    db = get_db()
    db.execute("DELETE FROM saidas WHERE id = ?", (saida_id,))
    db.commit()
    flash("Registro de saída excluído com sucesso.")
    return redirect(url_for("relatorios"))

    content = """
    <div class="card">
      <h2 style="margin-top:0;">Registrar saída / doação</h2>
      {% if not especies %}
        <p class="muted">Cadastre e registre entradas antes de lançar saídas.</p>
      {% else %}
      <form method="post">
        <div class="grid">
          <div>
            <label>Espécie *</label>
            <select name="especie_id" required>
              <option value="">Selecione</option>
              {% for e in especies %}
                <option value="{{ e.id }}">{{ e.nome_popular }} ({{ e.codigo }}) - estoque: {{ e.estoque }}</option>
              {% endfor %}
            </select>
          </div>

          <div>
            <label>Beneficiário</label>
            <select name="beneficiario_id">
              <option value="">Selecione</option>
              {% for b in beneficiarios %}
                <option value="{{ b.id }}">{{ b.nome }}{% if b.cpf %} - {{ b.cpf }}{% endif %}</option>
              {% endfor %}
            </select>
          </div>

          <div>
            <label>Quantidade *</label>
            <input type="number" name="quantidade" min="1" required>
          </div>

          <div>
            <label>Data da saída *</label>
            <input type="date" name="data_saida" required>
          </div>

          <div>
            <label>Finalidade</label>
            <input type="text" name="finalidade" placeholder="Arborização, recuperação, doação...">
          </div>

          <div>
            <label>É para evento?</label>
            <select name="evento">
              <option value="Não">Não</option>
              <option value="Sim">Sim</option>
            </select>
          </div>

          <div>
            <label>Nome do evento</label>
            <input type="text" name="evento_nome" placeholder="Informe o evento, se houver">
          </div>

          <div>
            <label>Projeto Arboriza Crateús?</label>
            <select name="projeto_arboriza">
              <option value="Não">Não</option>
              <option value="Sim">Sim</option>
            </select>
          </div>

          <div>
            <label>Responsável</label>
            <input type="text" name="responsavel">
          </div>

          <div style="grid-column:1 / -1;">
            <label>Observações</label>
            <textarea name="observacoes"></textarea>
          </div>
        </div>

        <div class="actions">
          <button class="btn" type="submit">Salvar saída</button>
          <a class="btn secondary" href="{{ url_for('novo_beneficiario') }}">Cadastrar novo beneficiário</a>
        </div>
      </form>
      {% endif %}
    </div>
    """
    return render_page(
        content,
        title="Nova saída",
        especies=especies,
        beneficiarios=beneficiarios
    )

    content = """
    <div class="card">
      <h2>Nova saída</h2>
      <form method="post">
        <label>Espécie</label>
        <select name="especie_id">
          {% for e in especies %}
            <option value="{{ e.id }}">{{ e.nome_popular }}</option>
          {% endfor %}
        </select>

        <label>Data</label>
        <input type="date" name="data_saida">

        <label>Quantidade</label>
        <input type="number" name="quantidade">

        <label>Beneficiário</label>
        <input type="text" name="beneficiario">

        <button class="btn">Salvar</button>
      </form>
    </div>
    """
    return render_page(content, title="Saída", especies=especies)


# =========================
# QR CODE
# =========================
@app.route("/qrcode/<int:id>")
def gerar_qr(id):
    link = f"http://127.0.0.1:5000/publico/{id}"
    img = qrcode.make(link)
    buf = BytesIO()
    img.save(buf)
    buf.seek(0)
    return send_file(buf, mimetype="image/png")

@app.route("/relatorios")
def relatorios():
    db = get_db()

    data_inicio = request.args.get("data_inicio", "").strip()
    data_fim = request.args.get("data_fim", "").strip()

    filtro_sql = ""
    params = []

    if data_inicio and data_fim:
        filtro_sql = "WHERE s.data_saida BETWEEN ? AND ?"
        params = [data_inicio, data_fim]
    elif data_inicio:
        filtro_sql = "WHERE s.data_saida >= ?"
        params = [data_inicio]
    elif data_fim:
        filtro_sql = "WHERE s.data_saida <= ?"
        params = [data_fim]

    saidas = db.execute(f"""
         SELECT
        s.id,
        e.nome_popular,
        s.data_saida,
        s.quantidade,
        b.nome AS beneficiario,
        s.evento_nome,
        s.projeto_arboriza
    FROM saidas s
    JOIN especies e ON e.id = s.especie_id
    LEFT JOIN beneficiarios b ON b.id = s.beneficiario_id
    ORDER BY s.id DESC
""").fetchall()

    content = """
    <div class="card">
      <h2>Relatórios</h2>

      <form method="get" style="margin-top:16px;">
        <div class="grid" style="grid-template-columns:1fr 1fr 1fr;">
          <div>
            <label>Data inicial</label>
            <input type="date" name="data_inicio" value="{{ data_inicio }}">
          </div>
          <div>
            <label>Data final</label>
            <input type="date" name="data_fim" value="{{ data_fim }}">
          </div>
          <div class="actions" style="align-items:end;">
            <button class="btn" type="submit">Filtrar</button>
          </div>
        </div>
      </form>

      <div class="actions" style="margin-top:16px;">
        <a class="btn secondary" href="{{ url_for('exportar_relatorio_csv', data_inicio=data_inicio, data_fim=data_fim) }}">Baixar CSV</a>
        <a class="btn secondary" href="{{ url_for('exportar_relatorio_pdf', data_inicio=data_inicio, data_fim=data_fim) }}">Baixar PDF</a>
        <a class="btn secondary" href="{{ url_for('exportar_relatorio_docx', data_inicio=data_inicio, data_fim=data_fim) }}">Baixar DOCX</a>
      </div>
    </div>

    <div class="card">
      <h3>Saídas registradas</h3>

      {% if saidas %}
      <table>
        <thead>
          <tr>
            <th>Data</th>
            <th>Espécie</th>
            <th>Qtd.</th>
            <th>Beneficiário</th>
            <th>Evento</th>
            <th>Arboriza Crateús</th>
            <th>Ações</th>
          </tr>
        </thead>
        <tbody>
          {% for s in saidas %}
          <tr>
            <td>{{ s.data_saida }}</td>
            <td>{{ s.nome_popular }}</td>
            <td>{{ s.quantidade }}</td>
            <td>{{ s.beneficiario or '-' }}</td>
            <td>{{ s.evento_nome or '-' }}</td>
            <td>{{ s.projeto_arboriza or 'Não' }}</td>

            <td>
  <form method="post"
        action="{{ url_for('excluir_saida', saida_id=s.id) }}"
        onsubmit="return confirm('Deseja excluir este registro?');">

    <button type="submit" class="btn" style="background:#b91c1c;">
      Excluir
    </button>
  </form>
</td>
          </tr>
          {% endfor %}
        </tbody>
      </table>
      {% else %}
      <p>Nenhuma saída encontrada para o período informado.</p>
      {% endif %}
    </div>
    """

    return render_page(
        content,
        title="Relatórios",
        saidas=saidas,
        data_inicio=data_inicio,
        data_fim=data_fim
    )
@app.route("/relatorios/exportar/csv")
def exportar_relatorio_csv():
    data_inicio = request.args.get("data_inicio", "").strip()
    data_fim = request.args.get("data_fim", "").strip()

    saidas = buscar_saidas_filtradas(data_inicio, data_fim)

    output = StringIO()
    writer = csv.writer(output, delimiter=';')

    writer.writerow(["Data", "Espécie", "Quantidade", "Beneficiário", "Evento", "Arboriza Crateús"])

    for s in saidas:
        writer.writerow([
            s["data_saida"],
            s["nome_popular"],
            s["quantidade"],
            s["beneficiario"] or "",
            s["evento_nome"] or "",
            s["projeto_arboriza"] or "Não"
        ])

    response = make_response(output.getvalue())
    response.headers["Content-Type"] = "text/csv; charset=utf-8"
    response.headers["Content-Disposition"] = "attachment; filename=relatorio_viveiro.csv"
    return response

@app.route("/relatorios/exportar/pdf")
def exportar_relatorio_pdf():
    data_inicio = request.args.get("data_inicio", "").strip()
    data_fim = request.args.get("data_fim", "").strip()

    saidas = buscar_saidas_filtradas(data_inicio, data_fim)

    buffer = BytesIO()
    pdf = canvas.Canvas(buffer, pagesize=A4)
    largura, altura = A4

    y = altura - 40
    pdf.setFont("Helvetica-Bold", 14)
    pdf.drawString(40, y, "Relatório de Saídas - Eco Mudas Crateús")

    y -= 25
    pdf.setFont("Helvetica", 10)
    periodo = f"Período: {data_inicio or 'início'} até {data_fim or 'fim'}"
    pdf.drawString(40, y, periodo)

    y -= 30
    pdf.setFont("Helvetica-Bold", 9)
    pdf.drawString(40, y, "Data")
    pdf.drawString(100, y, "Espécie")
    pdf.drawString(250, y, "Qtd.")
    pdf.drawString(290, y, "Beneficiário")
    pdf.drawString(430, y, "Evento")
    pdf.drawString(500, y, "Arboriza")

    y -= 15
    pdf.setFont("Helvetica", 8)

    for s in saidas:
        if y < 40:
            pdf.showPage()
            y = altura - 40
            pdf.setFont("Helvetica", 8)

        pdf.drawString(40, y, str(s["data_saida"]))
        pdf.drawString(100, y, str(s["nome_popular"])[:25])
        pdf.drawString(250, y, str(s["quantidade"]))
        pdf.drawString(290, y, str(s["beneficiario"] or "-")[:25])
        pdf.drawString(430, y, str(s["evento_nome"] or "-")[:12])
        pdf.drawString(500, y, str(s["projeto_arboriza"] or "Não")[:8])
        y -= 14

    pdf.save()
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="relatorio_viveiro.pdf",
        mimetype="application/pdf"
    )
@app.route("/relatorios/exportar/docx")
def exportar_relatorio_docx():
    data_inicio = request.args.get("data_inicio", "").strip()
    data_fim = request.args.get("data_fim", "").strip()

    saidas = buscar_saidas_filtradas(data_inicio, data_fim)

    doc = Document()
    doc.add_heading("Relatório de Saídas - Eco Mudas Crateús", level=1)
    doc.add_paragraph(f"Período: {data_inicio or 'início'} até {data_fim or 'fim'}")

    tabela = doc.add_table(rows=1, cols=6)
    cabecalho = tabela.rows[0].cells
    cabecalho[0].text = "Data"
    cabecalho[1].text = "Espécie"
    cabecalho[2].text = "Qtd."
    cabecalho[3].text = "Beneficiário"
    cabecalho[4].text = "Evento"
    cabecalho[5].text = "Arboriza Crateús"

    for s in saidas:
        row = tabela.add_row().cells
        row[0].text = str(s["data_saida"])
        row[1].text = str(s["nome_popular"])
        row[2].text = str(s["quantidade"])
        row[3].text = str(s["beneficiario"] or "-")
        row[4].text = str(s["evento_nome"] or "-")
        row[5].text = str(s["projeto_arboriza"] or "Não")

    buffer = BytesIO()
    doc.save(buffer)
    buffer.seek(0)

    return send_file(
        buffer,
        as_attachment=True,
        download_name="relatorio_viveiro.docx",
        mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    )



@app.route("/publico/especies/<int:especie_id>")
def pagina_publica_especie(especie_id):
    db = get_db()
    especie = db.execute(
        "SELECT * FROM especies WHERE id = ?",
        (especie_id,)
    ).fetchone()

    if not especie:
        abort(404)

    html = """
    <!doctype html>
    <html lang="pt-BR">
    <head>
      <meta charset="utf-8">
      <meta name="viewport" content="width=device-width,initial-scale=1">
      <title>{{ especie.nome_popular }}</title>
      <style>
        body{
          margin:0;
          font-family:Arial, Helvetica, sans-serif;
          background:#f4fbf5;
          color:#1f2937;
        }
        .wrap{
          max-width:800px;
          margin:24px auto;
          padding:16px;
        }
        .card{
          background:white;
          border:1px solid #d7ead9;
          border-radius:18px;
          padding:24px;
          box-shadow:0 2px 10px rgba(0,0,0,.05);
        }
        .tag{
          display:inline-block;
          background:#eef9ef;
          border:1px solid #d7ead9;
          color:#14532d;
          padding:6px 10px;
          border-radius:999px;
          font-size:12px;
          font-weight:700;
          margin:0 8px 8px 0;
        }
        h1{
          margin-top:0;
          color:#14532d;
        }
        .muted{
          color:#6b7280;
        }
      </style>
    </head>
    <body>
      <div class="wrap">
        <div class="card">
          <span class="tag">Viveiro Municipal de Crateús</span>
          <span class="tag">{{ especie.codigo }}</span>

          <h1>{{ especie.nome_popular }}</h1>

          <p class="muted"><strong>Nome científico:</strong> {{ especie.nome_cientifico or '-' }}</p>
          <p><strong>Categoria:</strong> {{ especie.categoria or '-' }}</p>
          <p><strong>Família botânica:</strong> {{ especie.familia or '-' }}</p>
          <p><strong>Origem:</strong> {{ especie.origem or '-' }}</p>
          <p><strong>Porte:</strong> {{ especie.porte or '-' }}</p>
          <p><strong>Luminosidade:</strong> {{ especie.luminosidade or '-' }}</p>
          <p><strong>Rega:</strong> {{ especie.rega or '-' }}</p>
          <p><strong>Indicação de plantio:</strong> {{ especie.indicacao or '-' }}</p>
          <p><strong>Benefícios ambientais:</strong> {{ especie.beneficios or '-' }}</p>
          <p><strong>Descrição:</strong> {{ especie.descricao or '-' }}</p>
        </div>
      </div>
    </body>
    </html>
    """
    return render_template_string(html, especie=especie)

@app.route("/especies/<int:especie_id>/qrcode")
def qr_code_especie(especie_id):
    db = get_db()
    especie = db.execute(
        "SELECT * FROM especies WHERE id = ?",
        (especie_id,)
    ).fetchone()

    if not especie:
        abort(404)

    link = url_for("pagina_publica_especie", especie_id=especie_id, _external=True)

    img = qrcode.make(link)
    buf = BytesIO()
    img.save(buf, format="PNG")
    buf.seek(0)

    filename = f"qrcode_{quote(especie['codigo'])}.png"
    return send_file(buf, mimetype="image/png", download_name=filename)

@app.route("/especies/<int:especie_id>/etiqueta")
def imprimir_etiqueta(especie_id):
    db = get_db()
    especie = db.execute(
        "SELECT * FROM especies WHERE id = ?",
        (especie_id,)
    ).fetchone()

    if not especie:
        abort(404)

    html = """
    <!doctype html>
    <html lang="pt-BR">
    <head>
      <meta charset="utf-8">
      <title>Etiqueta - {{ especie.nome_popular }}</title>
      <style>
        body{
          font-family: Arial, Helvetica, sans-serif;
          margin: 18px;
        }
        .label{
          width: 420px;
          border: 2px solid #166534;
          border-radius: 16px;
          padding: 16px;
          background: white;
        }
        h1{
          margin: 0 0 8px;
          font-size: 28px;
          color: #14532d;
        }
        p{
          margin: 6px 0;
          font-size: 15px;
        }
        .code{
          font-weight: 700;
          color: #14532d;
        }
        .qr{
          margin-top: 12px;
        }
        .btn{
          display: inline-block;
          margin-bottom: 14px;
          background: #166534;
          color: white;
          text-decoration: none;
          padding: 10px 14px;
          border-radius: 10px;
        }
        @media print{
          .btn{display:none}
        }
      </style>
    </head>
    <body>
      <a href="#" class="btn" onclick="window.print()">Imprimir etiqueta</a>

      <div class="label">
        <h1>{{ especie.nome_popular }}</h1>
        <p><strong>Nome científico:</strong> {{ especie.nome_cientifico or '-' }}</p>
        <p><strong>Categoria:</strong> {{ especie.categoria or '-' }}</p>
        <p class="code">Código: {{ especie.codigo }}</p>

        <div class="qr">
          <img src="{{ url_for('qr_code_especie', especie_id=especie.id) }}" alt="QR Code" width="170">
        </div>
      </div>
    </body>
    </html>
    """
    return render_template_string(html, especie=especie)
# =========================
# INICIALIZAÇÃO
# =========================
if __name__ == "__main__":
    init_db()
    app.run(debug=True)
