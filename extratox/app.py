import os, io, uuid
import pandas as pd
from flask import (Flask, render_template, request, redirect,
                   url_for, session, send_file)
from motor import realizar_auditoria, gerar_excel_calculos, RUBRICAS_MESTRE

app = Flask(__name__)
app.secret_key = os.environ.get("SECRET_KEY", "extratox-edson-2024-secret")
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024

UPLOAD_FOLDER = os.path.join(os.path.dirname(__file__), 'uploads')
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

USUARIO = os.environ.get("LOGIN_EMAIL", "edson.senabr@gmail.com")
SENHA   = os.environ.get("LOGIN_SENHA", "Edsonsena14")

def check_login(email, senha):
    return email.strip() == USUARIO and senha == SENHA

@app.route("/", methods=["GET","POST"])
def login():
    if session.get("autenticado"):
        return redirect(url_for("dashboard"))
    erro = None
    if request.method == "POST":
        if check_login(request.form.get("email",""), request.form.get("senha","")):
            session["autenticado"] = True
            return redirect(url_for("dashboard"))
        erro = "Credenciais inválidas — verifique e-mail e senha"
    return render_template("login.html", erro=erro)

@app.route("/logout")
def logout():
    session.clear()
    return redirect(url_for("login"))

@app.route("/dashboard", methods=["GET","POST"])
def dashboard():
    if not session.get("autenticado"):
        return redirect(url_for("login"))
    todas   = list(RUBRICAS_MESTRE.keys())
    sel     = session.get("rubricas_sel", todas)
    resultado = None
    erro      = None

    if request.method == "POST":
        action = request.form.get("action","")
        if action == "auditar":
            sel = request.form.getlist("rubricas")
            session["rubricas_sel"] = sel
            f   = request.files.get("pdf")
            if not f or f.filename == "":
                erro = "Nenhum arquivo selecionado."
            elif not f.filename.lower().endswith(".pdf"):
                erro = "Apenas arquivos PDF são aceitos."
            elif not sel:
                erro = "Selecione ao menos uma rubrica."
            else:
                fpath = os.path.join(UPLOAD_FOLDER, uuid.uuid4().hex+".pdf")
                f.save(fpath)
                try:
                    rows = realizar_auditoria(fpath, sel)
                    if not rows:
                        erro = "Nenhuma cobrança indevida encontrada."
                    else:
                        df = pd.DataFrame(rows)
                        df["V_NUM"] = (df["VALOR"]
                                       .str.replace(".","",regex=False)
                                       .str.replace(",",".",regex=False)
                                       .astype(float))
                        session["resultado_json"] = df.to_json(orient="records", force_ascii=False)
                except Exception as e:
                    erro = f"Erro ao processar PDF: {e}"
                finally:
                    if os.path.exists(fpath): os.remove(fpath)
        elif action == "limpar":
            session.pop("resultado_json", None)
            return redirect(url_for("dashboard"))

    if session.get("resultado_json") and not erro:
        df = pd.read_json(io.StringIO(session["resultado_json"]), orient="records")
        resultado = {
            "total":       round(float(df["V_NUM"].sum()), 2),
            "lancamentos": len(df),
            "categorias":  int(df["CATEGORIA"].nunique()),
            "rows":        df[["DATA","CATEGORIA","VALOR","HISTÓRICO"]].to_dict(orient="records"),
            "cats":        df["CATEGORIA"].unique().tolist(),
            "por_cat":     {k: round(float(v),2) for k,v in df.groupby("CATEGORIA")["V_NUM"].sum().items()},
        }

    return render_template("dashboard.html",
                           rubricas=todas, sel=sel,
                           resultado=resultado, erro=erro)

@app.route("/download/<categoria>")
def download(categoria):
    if not session.get("autenticado") or not session.get("resultado_json"):
        return redirect(url_for("login"))
    df = pd.read_json(io.StringIO(session["resultado_json"]), orient="records")
    df["V_NUM"] = (df["VALOR"]
                   .str.replace(".","",regex=False)
                   .str.replace(",",".",regex=False)
                   .astype(float))
    df_cat = df[df["CATEGORIA"] == categoria]
    if df_cat.empty: return "Não encontrado", 404
    excel = gerar_excel_calculos(df_cat, categoria)
    return send_file(io.BytesIO(excel),
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        as_attachment=True,
        download_name=f"Tabela_{categoria.replace(' ','_')}.xlsx")

if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5000))
    app.run(debug=False, host="0.0.0.0", port=port)
