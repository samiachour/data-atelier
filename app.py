from __future__ import annotations

import io
import os
import re
import secrets
from dataclasses import dataclass
from typing import Any

import pandas as pd
from flask import Flask, abort, flash, redirect, render_template_string, request, send_file, session, url_for
from werkzeug.utils import secure_filename

MAX_UPLOAD_BYTES = 16 * 1024 * 1024
ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".csv"}
TRANSFORMATIONS = {
    "none": "Aucune",
    "trim": "Supprimer les espaces autour du texte",
    "upper": "Mettre en majuscules",
    "lower": "Mettre en minuscules",
    "title": "Mettre en forme de titre",
    "numeric": "Convertir en nombre",
    "date": "Convertir en date",
}

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.environ.get("FLASK_SECRET_KEY") or secrets.token_hex(32),
    MAX_CONTENT_LENGTH=MAX_UPLOAD_BYTES,
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
)

# Data is held only in this process and keyed by an unpredictable session ID.
_datasets: dict[str, pd.DataFrame] = {}
_source_names: dict[str, str] = {}
_target_schemas: dict[str, list[str]] = {}
_mappings: dict[str, dict[str, str]] = {}
_transforms: dict[str, dict[str, str]] = {}


def _session_id() -> str:
    if "dataset_id" not in session:
        session["dataset_id"] = secrets.token_urlsafe(24)
    return session["dataset_id"]


def _read_uploaded_file(filename: str, content: bytes) -> pd.DataFrame:
    extension = os.path.splitext(filename)[1].lower()
    if extension not in ALLOWED_EXTENSIONS:
        raise ValueError("Format non pris en charge. Choisissez un fichier .xlsx, .xls ou .csv.")
    if not content:
        raise ValueError("Le fichier est vide.")

    if extension == ".csv":
        errors: list[Exception] = []
        for encoding in ("utf-8-sig", "cp1252", "latin-1"):
            try:
                return pd.read_csv(io.BytesIO(content), sep=None, engine="python", encoding=encoding)
            except (UnicodeDecodeError, pd.errors.ParserError) as exc:
                errors.append(exc)
        raise ValueError(f"Impossible de lire le CSV : {errors[-1]}")
    try:
        return pd.read_excel(io.BytesIO(content))
    except Exception as exc:
        raise ValueError(f"Impossible de lire le fichier Excel : {exc}") from exc


def _parse_schema(text: str) -> list[str]:
    fields = [line.strip() for line in re.split(r"[\n,;]", text) if line.strip()]
    if not fields:
        raise ValueError("Saisissez au moins une colonne cible.")
    if len(fields) != len(set(fields)):
        raise ValueError("Les noms de colonnes cibles doivent être uniques.")
    return fields


def _transform_column(series: pd.Series, operation: str) -> pd.Series:
    if operation == "none":
        return series
    if operation == "trim":
        return series.map(lambda value: value.strip() if isinstance(value, str) else value)
    if operation == "upper":
        return series.map(lambda value: value.upper() if isinstance(value, str) else value)
    if operation == "lower":
        return series.map(lambda value: value.lower() if isinstance(value, str) else value)
    if operation == "title":
        return series.map(lambda value: value.title() if isinstance(value, str) else value)
    if operation == "numeric":
        return pd.to_numeric(series, errors="coerce")
    if operation == "date":
        return pd.to_datetime(series, errors="coerce", dayfirst=True)
    raise ValueError("Transformation inconnue.")


def _transformed_frame(dataset_id: str) -> tuple[pd.DataFrame, list[str]]:
    source = _datasets[dataset_id]
    schema = _target_schemas.get(dataset_id, [])
    mappings = _mappings.get(dataset_id, {})
    transforms = _transforms.get(dataset_id, {})
    columns: dict[str, pd.Series] = {}
    unmapped_targets: list[str] = []

    for target in schema:
        source_column = next(
            (column for column, mapped_target in mappings.items() if mapped_target == target),
            None,
        )
        if source_column is None or source_column not in source.columns:
            columns[target] = pd.Series(pd.NA, index=source.index, dtype="object")
            unmapped_targets.append(target)
        else:
            columns[target] = _transform_column(
                source[source_column].copy(), transforms.get(source_column, "none")
            )
    return pd.DataFrame(columns, index=source.index), unmapped_targets


def _ensure_csrf_token() -> str:
    if "csrf_token" not in session:
        session["csrf_token"] = secrets.token_urlsafe(32)
    return session["csrf_token"]


@app.before_request
def validate_csrf() -> None:
    if request.method == "POST":
        expected = session.get("csrf_token")
        supplied = request.form.get("csrf_token", "")
        if not expected or not secrets.compare_digest(expected, supplied):
            abort(400, description="Jeton de formulaire invalide. Rechargez la page et réessayez.")


BASE = """
<!doctype html>
<html lang="fr">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>{{ title }} · Data Atelier</title>
  <style>
    :root { color-scheme: light; --ink:#172b4d; --muted:#60718a; --line:#dce4ef; --blue:#2457d6; --pale:#f4f7fc; }
    * { box-sizing:border-box; }
    body { margin:0; color:var(--ink); background:var(--pale); font:15px/1.5 system-ui,-apple-system,"Segoe UI",sans-serif; }
    header { background:#fff; border-bottom:1px solid var(--line); padding:18px max(24px,calc((100vw - 1180px)/2)); }
    header a { color:inherit; text-decoration:none; font-weight:750; font-size:19px; }
    main { max-width:1180px; margin:34px auto; padding:0 22px 48px; }
    h1 { margin:.2em 0; font-size:30px; letter-spacing:-.03em; }
    h2 { font-size:20px; margin:0 0 12px; }
    p { color:var(--muted); }
    .card { background:#fff; border:1px solid var(--line); border-radius:14px; padding:22px; margin:18px 0; box-shadow:0 5px 16px #17345a08; }
    .grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(170px,1fr)); gap:12px; }
    .metric { padding:14px; background:#f7f9fd; border-radius:10px; }
    .metric strong { display:block; font-size:22px; }
    label { display:block; font-weight:650; margin:0 0 6px; }
    input[type=file], input[type=text], select, textarea { width:100%; border:1px solid #cbd6e5; border-radius:8px; padding:10px 11px; font:inherit; background:#fff; color:var(--ink); }
    textarea { min-height:112px; resize:vertical; }
    button, .button { display:inline-block; border:0; border-radius:8px; padding:10px 15px; background:var(--blue); color:white; font:inherit; font-weight:700; cursor:pointer; text-decoration:none; }
    .secondary { color:var(--ink); background:#e9eef8; }
    .row { display:grid; grid-template-columns:1.2fr 1.1fr 1.5fr; gap:12px; align-items:end; padding:12px 0; border-bottom:1px solid var(--line); }
    .row.head { font-weight:700; color:var(--muted); font-size:13px; }
    .muted { color:var(--muted); font-size:13px; }
    .flash { background:#fff4d6; border:1px solid #f1d98e; padding:12px 15px; border-radius:8px; margin:12px 0; }
    .table-wrap { overflow:auto; max-height:430px; border:1px solid var(--line); border-radius:9px; }
    table { border-collapse:collapse; width:100%; background:#fff; white-space:nowrap; }
    th,td { padding:9px 11px; border-bottom:1px solid #e8edf4; text-align:left; }
    th { position:sticky; top:0; background:#f4f7fc; z-index:1; }
    .toolbar { display:flex; flex-wrap:wrap; gap:10px; align-items:center; }
    .toolbar input { max-width:330px; }
    .badge { background:#eef3ff; border-radius:99px; padding:4px 9px; color:#274da5; font-size:12px; }
    .actions { display:flex; gap:10px; flex-wrap:wrap; }
    @media(max-width:700px) { main { margin:22px auto; } .row { grid-template-columns:1fr; gap:5px; } .row.head { display:none; } h1 { font-size:25px; } }
  </style>
</head>
<body>
<header><a href="{{ url_for('index') }}">Data Atelier <span class="badge">local</span></a></header>
<main>
  {% with messages = get_flashed_messages() %}
    {% for message in messages %}<div class="flash">{{ message }}</div>{% endfor %}
  {% endwith %}
  {{ body|safe }}
</main>
<script>
  const search = document.querySelector("#table-search");
  if (search) search.addEventListener("input", () => {
    const q = search.value.toLocaleLowerCase();
    document.querySelectorAll("#data-table tbody tr").forEach(row => {
      row.hidden = !row.innerText.toLocaleLowerCase().includes(q);
    });
  });
  document.querySelectorAll("#data-table th").forEach((header, index) => {
    header.addEventListener("click", () => {
      const table = header.closest("table"), body = table.tBodies[0];
      const ascending = header.dataset.order !== "asc";
      header.dataset.order = ascending ? "asc" : "desc";
      [...body.rows].sort((a,b) => {
        const x=a.cells[index].innerText, y=b.cells[index].innerText;
        return (x.localeCompare(y, undefined, {numeric:true}) || 0) * (ascending ? 1 : -1);
      }).forEach(row => body.appendChild(row));
    });
  });
</script>
</body></html>
"""


def _render(title: str, content: str, **context: Any):
    body = render_template_string(content, csrf_token=_ensure_csrf_token(), **context)
    return render_template_string(BASE, title=title, body=body)


def _data_table(frame: pd.DataFrame, limit: int = 200) -> str:
    shown = frame.head(limit)
    if shown.empty:
        return '<p class="muted">Aucune donnée à afficher.</p>'
    headers = "".join(f"<th>{_escape(col)}</th>" for col in shown.columns)
    rows = []
    for _, row in shown.iterrows():
        cells = "".join(f"<td>{_escape(_display(value))}</td>" for value in row)
        rows.append(f"<tr>{cells}</tr>")
    return f'<div class="table-wrap"><table id="data-table"><thead><tr>{headers}</tr></thead><tbody>{"".join(rows)}</tbody></table></div>'


def _escape(value: Any) -> str:
    from html import escape
    return escape(str(value), quote=True)


def _display(value: Any) -> str:
    if pd.isna(value):
        return ""
    return str(value)


@app.route("/", methods=["GET", "POST"])
def index():
    dataset_id = _session_id()
    if request.method == "POST":
        uploaded = request.files.get("file")
        if uploaded is None or not uploaded.filename:
            flash("Sélectionnez un fichier à charger.")
            return redirect(url_for("index"))
        name = secure_filename(uploaded.filename)
        try:
            frame = _read_uploaded_file(name, uploaded.read())
            if frame.shape[1] == 0:
                raise ValueError("Le fichier ne contient aucune colonne.")
            _datasets[dataset_id] = frame
            _source_names[dataset_id] = name
            _target_schemas[dataset_id] = [str(column) for column in frame.columns]
            _mappings[dataset_id] = {str(column): str(column) for column in frame.columns}
            _transforms[dataset_id] = {}
            flash(f"Fichier chargé : {len(frame):,} lignes et {len(frame.columns)} colonnes.".replace(",", " "))
            return redirect(url_for("index"))
        except ValueError as exc:
            flash(str(exc))
        except Exception as exc:
            flash(f"Erreur de lecture : {exc}")

    frame = _datasets.get(dataset_id)
    if frame is None:
        content = """
        <h1>Importez et transformez vos données</h1>
        <p>Chargez un fichier, faites correspondre ses colonnes à votre schéma cible, prévisualisez les transformations et exportez le résultat.</p>
        <section class="card">
          <h2>Charger un fichier</h2>
          <form method="post" enctype="multipart/form-data">
            <input type="hidden" name="csrf_token" value="{{ csrf_token }}">
            <label for="file">Fichier Excel ou CSV (.xlsx, .xls, .csv)</label>
            <input id="file" name="file" type="file" accept=".xlsx,.xls,.csv" required>
            <p class="muted">Taille maximale : 16 Mo. Les fichiers restent en mémoire et ne sont pas conservés après le redémarrage.</p>
            <button type="submit">Charger et analyser</button>
          </form>
        </section>
        """
        return _render("Importer", content)

    type_rows = []
    for column in frame.columns:
        sample = next((_display(value) for value in frame[column].dropna().head(1)), "")
        type_rows.append({"column": str(column), "dtype": str(frame[column].dtype), "sample": sample})
    content = """
    <h1>Exploration des données</h1>
    <p>Fichier : <strong>{{ filename }}</strong></p>
    <section class="card grid">
      <div class="metric"><span class="muted">Lignes</span><strong>{{ row_count }}</strong></div>
      <div class="metric"><span class="muted">Colonnes</span><strong>{{ column_count }}</strong></div>
      <div class="metric"><span class="muted">Taille du fichier source</span><strong>{{ size }}</strong></div>
    </section>
    <section class="card">
      <div class="toolbar"><h2 style="margin-right:auto">Aperçu</h2><input id="table-search" type="search" placeholder="Rechercher dans l’aperçu…" aria-label="Rechercher dans l’aperçu"></div>
      <p class="muted">Tri : cliquez sur un en-tête. Aperçu des {{ preview_count }} premières lignes (sur {{ row_count }}).</p>
      {{ table|safe }}
    </section>
    <section class="card">
      <h2>Colonnes et types détectés</h2>
      <div class="table-wrap"><table><thead><tr><th>Colonne</th><th>Type</th><th>Exemple</th></tr></thead><tbody>
      {% for item in types %}<tr><td>{{ item.column }}</td><td>{{ item.dtype }}</td><td>{{ item.sample }}</td></tr>{% endfor %}
      </tbody></table></div>
      <div class="actions" style="margin-top:16px">
        <a class="button" href="{{ url_for('mapping') }}">Définir les colonnes cibles et le mapping</a>
        <form method="post" action="{{ url_for('clear_data') }}"><input type="hidden" name="csrf_token" value="{{ csrf_token }}"><button class="secondary" type="submit">Effacer les données</button></form>
      </div>
    </section>
    """
    return _render("Aperçu", content, filename=_source_names.get(dataset_id, "fichier"),
                   row_count=f"{len(frame):,}".replace(",", " "), column_count=len(frame.columns),
                   size=f"{len(frame.memory_usage(deep=True)) and frame.memory_usage(deep=True).sum() / 1024:.1f} Ko",
                   preview_count=min(len(frame), 200), types=type_rows, table=_data_table(frame))


@app.post("/clear")
def clear_data():
    dataset_id = _session_id()
    _datasets.pop(dataset_id, None)
    _source_names.pop(dataset_id, None)
    _target_schemas.pop(dataset_id, None)
    _mappings.pop(dataset_id, None)
    _transforms.pop(dataset_id, None)
    flash("Données supprimées de la session.")
    return redirect(url_for("index"))


@app.route("/mapping", methods=["GET", "POST"])
def mapping():
    dataset_id = _session_id()
    frame = _datasets.get(dataset_id)
    if frame is None:
        flash("Chargez d’abord un fichier.")
        return redirect(url_for("index"))

    if request.method == "POST":
        try:
            if request.form.get("action") == "save_schema":
                schema_file = request.files.get("schema_file")
                if schema_file and schema_file.filename:
                    schema_frame = _read_uploaded_file(secure_filename(schema_file.filename), schema_file.read())
                    schema = [str(value).strip() for value in schema_frame.iloc[:, 0].dropna() if str(value).strip()]
                else:
                    schema = _parse_schema(request.form.get("target_schema", ""))
                if not schema:
                    raise ValueError("Le fichier de schéma ne contient aucun nom de colonne.")
                if len(schema) != len(set(schema)):
                    raise ValueError("Les noms de colonnes cibles doivent être uniques.")
                _target_schemas[dataset_id] = schema
                _mappings[dataset_id] = {
                    source: target for source, target in _mappings.get(dataset_id, {}).items()
                    if target in schema
                }
                flash("Schéma cible enregistré. Vous pouvez maintenant configurer le mapping.")
                return redirect(url_for("mapping"))

            schema = _target_schemas.get(dataset_id, [])
            if not schema:
                raise ValueError("Enregistrez d’abord au moins une colonne cible.")
            mappings: dict[str, str] = {}
            transforms: dict[str, str] = {}
            for index, source_column in enumerate(frame.columns):
                source_name = str(source_column)
                target = request.form.get(f"target_{index}", "").strip()
                transform = request.form.get(f"transform_{index}", "none")
                if target and target not in schema:
                    raise ValueError(f"La cible « {target} » ne figure pas dans le schéma.")
                if target in mappings.values():
                    raise ValueError(f"La colonne cible « {target} » est associée à plusieurs colonnes source.")
                if transform not in TRANSFORMATIONS:
                    raise ValueError("Transformation non autorisée.")
                if target:
                    mappings[source_name] = target
                    transforms[source_name] = transform
            _target_schemas[dataset_id] = schema
            _mappings[dataset_id] = mappings
            _transforms[dataset_id] = transforms
            flash("Schéma, mapping et transformations enregistrés.")
            return redirect(url_for("mapping"))
        except ValueError as exc:
            flash(str(exc))
        except Exception as exc:
            flash(f"Impossible de lire le schéma : {exc}")

    schema = _target_schemas.get(dataset_id, [])
    mappings = _mappings.get(dataset_id, {})
    transforms = _transforms.get(dataset_id, {})
    rows = [
        {
            "index": index,
            "source": str(column),
            "target": mappings.get(str(column), ""),
            "transform": transforms.get(str(column), "none"),
        }
        for index, column in enumerate(frame.columns)
    ]
    used = set(mappings.values())
    unused_sources = [row["source"] for row in rows if not row["target"]]
    unmapped_targets = [target for target in schema if target not in used]
    content = """
    <h1>Schéma cible et mapping</h1>
    <p>Associez chaque colonne source à une colonne cible. Les colonnes source laissées vides ne seront pas exportées.</p>
    <form method="post" enctype="multipart/form-data">
      <input type="hidden" name="csrf_token" value="{{ csrf_token }}">
      <section class="card">
        <h2>Colonnes cibles</h2>
        <label for="target_schema">Saisissez une colonne par ligne (ou séparez-les par virgule)</label>
        <textarea id="target_schema" name="target_schema" placeholder="nom&#10;prenom&#10;date_naissance&#10;telephone">{{ schema_text }}</textarea>
        <p class="muted">Vous pouvez également importer un fichier .xlsx, .xls ou .csv contenant une colonne de noms cibles.</p>
        <input type="file" name="schema_file" accept=".xlsx,.xls,.csv" aria-label="Fichier des colonnes cibles">
        <p><button type="submit" name="action" value="save_schema">Enregistrer le schéma cible</button></p>
      </section>
    </form>
    <form method="post">
      <input type="hidden" name="csrf_token" value="{{ csrf_token }}">
      <section class="card">
        <h2>Correspondance et transformation</h2>
        <div class="row head"><div>Colonne source</div><div>Colonne cible</div><div>Transformation</div></div>
        {% for row in rows %}
          <div class="row">
            <div><strong>{{ row.source }}</strong></div>
            <div><select name="target_{{ row.index }}" aria-label="Colonne cible pour {{ row.source }}">
              <option value="">— Ne pas utiliser —</option>
              {% for target in schema %}<option value="{{ target }}" {% if target == row.target %}selected{% endif %}>{{ target }}</option>{% endfor %}
            </select></div>
            <div><select name="transform_{{ row.index }}" aria-label="Transformation pour {{ row.source }}">
              {% for key, label in transformations.items() %}<option value="{{ key }}" {% if key == row.transform %}selected{% endif %}>{{ label }}</option>{% endfor %}
            </select></div>
          </div>
        {% endfor %}
        <p class="muted">La conversion numérique ou date invalide une valeur en valeur manquante plutôt que d’arrêter le traitement.</p>
        <button type="submit">Appliquer le mapping</button>
      </section>
    </form>
    <section class="card">
      <h2>État du mapping</h2>
      <p><strong>Cibles non alimentées :</strong> {{ unmapped_targets|join(", ") if unmapped_targets else "Aucune" }}</p>
      <p><strong>Sources non utilisées :</strong> {{ unused_sources|join(", ") if unused_sources else "Aucune" }}</p>
      <div class="actions">
        <a class="button secondary" href="{{ url_for('index') }}">Retour à l’aperçu</a>
        <a class="button" href="{{ url_for('preview') }}">Prévisualiser le résultat</a>
      </div>
    </section>
    """
    return _render("Mapping", content, schema_text="\n".join(schema), rows=rows, schema=schema,
                   transformations=TRANSFORMATIONS, unmapped_targets=unmapped_targets,
                   unused_sources=unused_sources)


@app.route("/preview")
def preview():
    dataset_id = _session_id()
    if dataset_id not in _datasets:
        return redirect(url_for("index"))
    result, missing = _transformed_frame(dataset_id)
    content = """
    <h1>Prévisualisation transformée</h1>
    <p>{{ row_count }} lignes · {{ column_count }} colonnes cibles</p>
    {% if missing %}<div class="flash">Colonnes cibles non alimentées et laissées vides : {{ missing|join(", ") }}</div>{% endif %}
    <section class="card">
      <div class="toolbar"><h2 style="margin-right:auto">Résultat</h2><input id="table-search" type="search" placeholder="Rechercher dans l’aperçu…" aria-label="Rechercher dans l’aperçu"></div>
      <p class="muted">Aperçu des {{ preview_count }} premières lignes. L’export contient toutes les lignes.</p>
      {{ table|safe }}
      <div class="actions" style="margin-top:16px">
        <a class="button secondary" href="{{ url_for('mapping') }}">Modifier le mapping</a>
        <a class="button" href="{{ url_for('export_file', format='xlsx') }}">Télécharger Excel</a>
        <a class="button" href="{{ url_for('export_file', format='csv') }}">Télécharger CSV</a>
      </div>
    </section>
    """
    return _render("Prévisualisation", content, row_count=f"{len(result):,}".replace(",", " "),
                   column_count=len(result.columns), preview_count=min(len(result), 200),
                   missing=missing, table=_data_table(result))


@app.route("/export/<format>")
def export_file(format: str):
    dataset_id = _session_id()
    if dataset_id not in _datasets:
        return redirect(url_for("index"))
    result, _ = _transformed_frame(dataset_id)
    filename = os.path.splitext(_source_names.get(dataset_id, "donnees"))[0] + "_transforme"

    if format == "csv":
        safe_result = result.copy()
        for column in safe_result.select_dtypes(include=["object", "string"]).columns:
            safe_result[column] = safe_result[column].map(
                lambda value: "'" + value if isinstance(value, str) and value.startswith(("=", "+", "-", "@")) else value
            )
        stream = io.BytesIO(safe_result.to_csv(index=False, encoding="utf-8-sig").encode("utf-8-sig"))
        return send_file(stream, as_attachment=True, download_name=f"{filename}.csv", mimetype="text/csv")
    if format == "xlsx":
        stream = io.BytesIO()
        with pd.ExcelWriter(stream, engine="xlsxwriter", engine_kwargs={"options": {"strings_to_formulas": False}}) as writer:
            result.to_excel(writer, index=False, sheet_name="Données")
        stream.seek(0)
        return send_file(
            stream, as_attachment=True, download_name=f"{filename}.xlsx",
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    abort(404)


@app.errorhandler(413)
def request_too_large(_error):
    return _render("Fichier trop volumineux", """
    <h1>Fichier trop volumineux</h1><p>La taille maximale autorisée est de 16 Mo.</p>
    <a class="button" href="{{ url_for('index') }}">Retour</a>
    """), 413


if __name__ == "__main__":
    app.run(host="127.0.0.1", port=int(os.environ.get("PORT", "5000")), debug=False)
