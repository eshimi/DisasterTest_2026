import io
import os
import json
import uuid
import datetime
from pathlib import Path
from flask import Flask, render_template, request, jsonify, send_file, redirect, url_for
from werkzeug.utils import secure_filename
import pandas as pd
from grader import grade_exam, grade_exam_group_based
from report_generator import generate_word_report
from playwright.sync_api import sync_playwright as _sync_playwright
import threading
from pypdf import PdfReader as _PdfReader, PdfWriter as _PdfWriter
from pypdf.generic import ArrayObject, FloatObject, NameObject, NullObject

# Playwright Sync APIはスレッドローカルで保持する必要がある
_pw_local = threading.local()

def _get_pw_browser():
    """呼び出しスレッドごとにPlaywright+Chromiumを起動・再利用する"""
    try:
        if not getattr(_pw_local, "instance", None):
            _pw_local.instance = _sync_playwright().start()
            _pw_local.browser  = _pw_local.instance.chromium.launch()
        elif not _pw_local.browser.is_connected():
            _pw_local.browser = _pw_local.instance.chromium.launch()
        return _pw_local.browser
    except Exception:
        # 壊れていたらリセットして再起動
        try: _pw_local.instance.stop()
        except Exception: pass
        _pw_local.instance = _sync_playwright().start()
        _pw_local.browser  = _pw_local.instance.chromium.launch()
        return _pw_local.browser

app = Flask(__name__)
app.secret_key = os.environ.get("FLASK_SECRET_KEY", "bousai-grader-2026")

def _mask_id(s):
    """ログインIDの中間部分をアスタリスクで伏字にする（先頭3文字＋末尾2文字を残す）"""
    s = str(s)
    if len(s) <= 5:
        return s[0] + '*' * (len(s) - 1)
    return s[:3] + '*' * (len(s) - 5) + s[-2:]

def _mask_id_scattered(s):
    """IDの一部の文字をランダムに見える形で伏字にする（先頭2・末尾1は残す、残りを散らばらせてマスク）"""
    s = str(s)
    if len(s) <= 3:
        return s[0] + '*' * (len(s) - 1)
    result = []
    for i, c in enumerate(s):
        if i < 2 or i == len(s) - 1:
            result.append(c)
        elif (ord(c) * 3 + i * 7) % 3 == 0:
            result.append('*')
        else:
            result.append(c)
    return ''.join(result)

@app.template_filter("mask_id")
def mask_id_filter(s):
    return _mask_id(s)

@app.template_filter("mask_id_scattered")
def mask_id_scattered_filter(s):
    return _mask_id_scattered(s)

@app.template_filter("strip_comp_note")
def strip_comp_note(text):
    """問題文末尾の '※評価対象コンピテンシー：...' を除去"""
    if not text:
        return text
    for marker in ["※評価対象コンピテンシー", "※評価対象　コンピテンシー"]:
        idx = text.find(marker)
        if idx != -1:
            return text[:idx].rstrip()
    return text

BASE_DIR = Path(__file__).parent
UPLOAD_DIR = BASE_DIR / "uploads"
RESULTS_DIR = BASE_DIR / "results"
EXAMS_DIR = BASE_DIR / "exams"
ALLOWED_EXTENSIONS = {".xlsx", ".xls", ".csv"}

for d in [UPLOAD_DIR, RESULTS_DIR, EXAMS_DIR]:
    d.mkdir(exist_ok=True)


def allowed_file(filename):
    return Path(filename).suffix.lower() in ALLOWED_EXTENSIONS


def load_excel(filepath):
    fp = Path(filepath)
    if fp.suffix.lower() == ".csv":
        return pd.read_csv(fp, encoding="utf-8-sig")
    return pd.read_excel(fp)


def list_exams():
    exams = []
    for meta_path in sorted(EXAMS_DIR.glob("*/meta.json"), key=lambda p: p.stat().st_mtime, reverse=True):
        with open(meta_path, encoding="utf-8") as f:
            exams.append(json.load(f))
    return exams


# ── トップ（採点開始） ─────────────────────────────────────────────────────────

@app.route("/")
def index():
    exams = list_exams()
    return render_template("index.html", exams=exams)


# ── 試験登録 ──────────────────────────────────────────────────────────────────

@app.route("/exam/new")
def exam_new():
    return render_template("exam_new.html")


@app.route("/exam/register", methods=["POST"])
def exam_register():
    """問題・採点基準ファイルを受け取り、試験設定として保存する"""
    exam_name = request.form.get("exam_name", "").strip()
    if not exam_name:
        return jsonify({"error": "試験名を入力してください"}), 400

    if "questions_file" not in request.files:
        return jsonify({"error": "問題ファイルをアップロードしてください"}), 400

    q_file = request.files["questions_file"]
    if not q_file.filename or not allowed_file(q_file.filename):
        return jsonify({"error": "Excel(.xlsx/.xls)またはCSV形式のファイルを選択してください"}), 400

    exam_id = str(uuid.uuid4())
    exam_dir = EXAMS_DIR / exam_id
    exam_dir.mkdir()

    ext = Path(q_file.filename).suffix
    q_path = exam_dir / f"questions{ext}"
    q_file.save(str(q_path))

    try:
        df = load_excel(q_path)
        columns = list(df.columns)
        meta = {
            "exam_id": exam_id,
            "name": exam_name,
            "created_at": datetime.date.today().strftime("%Y-%m-%d"),
            "questions_count": len(df),
            "columns": columns,
            "column_mapping": {},   # confirmed later via /exam/confirm_mapping
            "file_ext": ext,
        }
        with open(exam_dir / "meta.json", "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False, indent=2)

        return jsonify({
            "exam_id": exam_id,
            "exam_name": exam_name,
            "questions_count": len(df),
            "columns": columns,
        })
    except Exception as e:
        return jsonify({"error": f"ファイルの読み込みに失敗しました: {str(e)}"}), 400


@app.route("/exam/confirm_mapping", methods=["POST"])
def exam_confirm_mapping():
    """列マッピングを確定して試験設定を完成させる"""
    data = request.get_json()
    exam_id = data.get("exam_id")
    column_mapping = data.get("column_mapping", {})

    meta_path = EXAMS_DIR / exam_id / "meta.json"
    if not meta_path.exists():
        return jsonify({"error": "試験設定が見つかりません"}), 404

    with open(meta_path, encoding="utf-8") as f:
        meta = json.load(f)
    meta["column_mapping"] = column_mapping
    with open(meta_path, "w", encoding="utf-8") as f:
        json.dump(meta, f, ensure_ascii=False, indent=2)

    return jsonify({"ok": True, "exam_id": exam_id})


@app.route("/exam/list")
def exam_list_page():
    exams = list_exams()
    return render_template("exam_list.html", exams=exams)


@app.route("/exam/<exam_id>/delete", methods=["POST"])
def exam_delete(exam_id):
    import shutil
    exam_dir = EXAMS_DIR / exam_id
    if exam_dir.exists():
        shutil.rmtree(exam_dir)
    return redirect(url_for("exam_list_page"))


# ── 採点（回答ファイルのみアップロード） ────────────────────────────────────────

@app.route("/upload", methods=["POST"])
def upload():
    """
    2モード対応:
      - exam_id あり → 事前登録した問題を使用、回答ファイルのみ受け取る
      - exam_id なし → 問題・回答ファイルを両方受け取る（従来動作）
    """
    exam_id = request.form.get("exam_id", "").strip()
    a_file = request.files.get("answers_file")

    if not a_file or not a_file.filename:
        return jsonify({"error": "回答ファイルが選択されていません"}), 400
    if not allowed_file(a_file.filename):
        return jsonify({"error": "Excel(.xlsx/.xls)またはCSV形式のファイルのみ対応しています"}), 400

    session_id = str(uuid.uuid4())
    session_dir = UPLOAD_DIR / session_id
    session_dir.mkdir(parents=True)

    a_ext = Path(a_file.filename).suffix
    a_path = session_dir / f"answers{a_ext}"
    a_file.save(str(a_path))

    try:
        answers_df = load_excel(a_path)
        a_columns = list(answers_df.columns)

        if exam_id:
            # 事前登録モード
            meta_path = EXAMS_DIR / exam_id / "meta.json"
            if not meta_path.exists():
                return jsonify({"error": "指定された試験設定が見つかりません"}), 404
            with open(meta_path, encoding="utf-8") as f:
                meta = json.load(f)
            # セッションに exam_id を紐付け
            with open(session_dir / "exam_ref.json", "w", encoding="utf-8") as f:
                json.dump({"exam_id": exam_id}, f)
            return jsonify({
                "session_id": session_id,
                "mode": "preset",
                "exam_name": meta["name"],
                "questions_count": meta["questions_count"],
                "examinees_count": len(answers_df),
                "q_columns": meta["columns"],
                "a_columns": a_columns,
                "column_mapping": meta.get("column_mapping", {}),
            })
        else:
            # 両ファイルモード
            q_file = request.files.get("questions_file")
            if not q_file or not q_file.filename:
                return jsonify({"error": "問題ファイルが選択されていません"}), 400
            q_ext = Path(q_file.filename).suffix
            q_path = session_dir / f"questions{q_ext}"
            q_file.save(str(q_path))
            questions_df = load_excel(q_path)
            return jsonify({
                "session_id": session_id,
                "mode": "manual",
                "questions_count": len(questions_df),
                "examinees_count": len(answers_df),
                "q_columns": list(questions_df.columns),
                "a_columns": a_columns,
                "column_mapping": {},
            })
    except Exception as e:
        return jsonify({"error": f"ファイルの読み込みに失敗しました: {str(e)}"}), 400


@app.route("/grade", methods=["POST"])
def grade():
    data = request.get_json()
    session_id = data.get("session_id")
    column_mapping = data.get("column_mapping", {})

    if not session_id:
        return jsonify({"error": "セッションIDが不正です"}), 400

    session_dir = UPLOAD_DIR / session_id
    a_files = list(session_dir.glob("answers.*"))
    if not a_files:
        return jsonify({"error": "回答ファイルが見つかりません"}), 404

    # 問題ファイルの解決: セッション内 or 事前登録
    ref_path = session_dir / "exam_ref.json"
    if ref_path.exists():
        with open(ref_path, encoding="utf-8") as f:
            ref = json.load(f)
        exam_id = ref["exam_id"]
        q_files = list((EXAMS_DIR / exam_id).glob("questions.*"))
        if not q_files:
            return jsonify({"error": "試験設定の問題ファイルが見つかりません"}), 404
        # 登録済みマッピングをベースに、リクエスト側の値で上書き
        meta_path = EXAMS_DIR / exam_id / "meta.json"
        with open(meta_path, encoding="utf-8") as f:
            meta = json.load(f)
        merged_mapping = {**meta.get("column_mapping", {}), **column_mapping}
    else:
        q_files = list(session_dir.glob("questions.*"))
        if not q_files:
            return jsonify({"error": "問題ファイルが見つかりません"}), 404
        merged_mapping = column_mapping

    questions_df = load_excel(q_files[0])
    answers_df = load_excel(a_files[0])

    results_dir = RESULTS_DIR / session_id
    results_dir.mkdir(parents=True, exist_ok=True)

    try:
        # 班別モード（group_based）か通常モードかで分岐
        if ref_path.exists():
            group_q_path = EXAMS_DIR / exam_id / "group_questions.json"
        else:
            group_q_path = None

        if group_q_path and group_q_path.exists():
            with open(group_q_path, encoding="utf-8") as f:
                group_questions = json.load(f)
            results = grade_exam_group_based(group_questions, answers_df, merged_mapping, results_dir)
        else:
            results = grade_exam(questions_df, answers_df, merged_mapping, results_dir)

        with open(results_dir / "summary.json", "w", encoding="utf-8") as f:
            json.dump(results, f, ensure_ascii=False, indent=2)
        return jsonify({"session_id": session_id, "results": results})
    except Exception as e:
        import traceback
        return jsonify({"error": f"採点処理中にエラーが発生しました: {str(e)}", "detail": traceback.format_exc()}), 500


# ── レポート ──────────────────────────────────────────────────────────────────

def calc_genre_stats(results, examinee):
    """同ジャンル内での順位・平均を計算"""
    genre = examinee.get("genre", "")
    if not genre:
        return None
    same = [r for r in results if r.get("genre") == genre]
    if len(same) < 2:
        return None
    sorted_same = sorted(same, key=lambda x: x["percentage"], reverse=True)
    rank = next((i + 1 for i, r in enumerate(sorted_same) if r["id"] == examinee["id"]), None)
    avg = round(sum(r["percentage"] for r in same) / len(same), 1)
    return {"rank": rank, "total": len(same), "avg": avg}


def calc_genre_summaries(results, competency_cols):
    """ジャンル別サマリー統計"""
    from collections import defaultdict
    groups = defaultdict(list)
    for r in results:
        g = r.get("genre") or "未設定"
        groups[g].append(r)
    summaries = {}
    for g, members in groups.items():
        pcts = [m["percentage"] for m in members]
        comp_avgs = {}
        for c in competency_cols:
            rates = [m["comp_rates"].get(c, 0) for m in members]
            comp_avgs[c] = round(sum(rates) / len(rates), 1) if rates else 0
        summaries[g] = {
            "count": len(members),
            "avg_pct": round(sum(pcts) / len(pcts), 1),
            "max_pct": max(pcts),
            "min_pct": min(pcts),
            "comp_avgs": comp_avgs,
        }
    return summaries


def calc_scene_scores(examinee):
    """シーン別得点集計（コンピテンシー別内訳付き）"""
    scene_totals, scene_max = {}, {}
    scene_comp_totals, scene_comp_max = {}, {}
    for ans in examinee.get("answers", []):
        scene = ans.get("question_genre", "その他")
        scores = ans.get("competency_scores", {})
        total = sum(scores.values())
        mx = len(scores) * 2
        scene_totals[scene] = scene_totals.get(scene, 0) + total
        scene_max[scene]    = scene_max.get(scene, 0) + mx
        ct = scene_comp_totals.setdefault(scene, {})
        cm = scene_comp_max.setdefault(scene, {})
        for c, v in scores.items():
            ct[c] = ct.get(c, 0) + v
            cm[c] = cm.get(c, 0) + 2
    result = {}
    for s in scene_totals:
        mx = scene_max[s]
        ct = scene_comp_totals.get(s, {})
        cm = scene_comp_max.get(s, {})
        comp_breakdown = {
            c: {
                "total": ct[c],
                "max":   cm[c],
                "pct":   round(ct[c] / cm[c] * 100, 1) if cm[c] > 0 else 0,
            }
            for c in ct
        }
        result[s] = {
            "total":          scene_totals[s],
            "max":            mx,
            "pct":            round(scene_totals[s] / mx * 100, 1) if mx > 0 else 0,
            "comp_breakdown": comp_breakdown,
        }
    return result


def build_overall_comment(examinee, scene_scores):
    """スコアから総合評価コメントを生成（詳細・前向きトーン）"""
    comp_rates = examinee.get("comp_rates", {})
    comp_totals = examinee.get("comp_totals", {})
    comp_max = examinee.get("comp_max", {})
    pct = examinee.get("percentage", 0)
    name = _mask_id(examinee.get("id", "受験者"))

    # コンピテンシーを得点率でソート
    sorted_comps = sorted(comp_rates.items(), key=lambda x: x[1], reverse=True)
    strong_comps = [(c, r) for c, r in sorted_comps if r >= 70]
    grow_comps   = [(c, r) for c, r in sorted_comps if r < 70]
    best_comp    = sorted_comps[0] if sorted_comps else None
    low_comp     = sorted_comps[-1] if sorted_comps else None

    # シーンをソート
    ordered_scenes = [s for s in SCENE_ORDER if s in scene_scores]
    scene_pcts = {s: scene_scores[s]["pct"] for s in ordered_scenes}
    best_scene  = max(scene_pcts, key=scene_pcts.get) if scene_pcts else None
    worst_scene = min(scene_pcts, key=scene_pcts.get) if scene_pcts else None

    # ① 導入：得点率に応じた前向きな評価
    if pct >= 80:
        intro = (
            f"今回の試験において、{name}さんは総合得点率{pct}%という非常に高い水準を達成されました。"
            f"発災直後から複数日にわたる複雑なシナリオに対して、冷静かつ的確な判断を一貫して示されており、"
            f"危機管理のリーダーとして組織全体を牽引できる実力をお持ちです。この結果は、日頃からの高い意識と"
            f"継続的な学習の成果として、大変誇らしい成績です。"
        )
    elif pct >= 65:
        intro = (
            f"今回の試験において、{name}さんは総合得点率{pct}%を獲得されました。"
            f"複数のシーンを通じて安定した状況把握力と意思決定力を発揮しており、災害対応の現場で"
            f"中核的な役割を担えるレベルに達していることが確認できます。今回の結果は、これまでの"
            f"取り組みが着実に実を結んでいることを示しており、今後さらなる高みへの大きな足がかりとなります。"
        )
    elif pct >= 50:
        intro = (
            f"今回の試験において、{name}さんは総合得点率{pct}%を獲得されました。"
            f"災害対応における基本的な行動判断や情報処理の枠組みを身につけていることが確認でき、"
            f"今後の実践的な訓練や学習によって、さらに大きく成長できる可能性を感じさせる結果です。"
            f"今回の経験を自信の土台として、次のステップへと進んでいただければと思います。"
        )
    else:
        intro = (
            f"今回の試験において、{name}さんは総合得点率{pct}%という結果となりました。"
            f"一部の問題では的確な対応の視点も見受けられ、災害対応への意識や姿勢は十分に感じられます。"
            f"今回の試験を通じて、自身の対応力の傾向や課題を具体的に把握できたことは大きな収穫です。"
            f"この経験を次への学びに変えて、引き続き取り組んでいただければと思います。"
        )

    # ② 強みの言語化
    if strong_comps:
        strong_names = "・".join(f"「{c}」({r}%)" for c, r in strong_comps[:3])
        strength_comment = (
            f"特に{strong_names}のコンピテンシーにおいて高い達成率を示しており、"
            f"情報を収集・整理し、周囲と連携しながら対応を進める力が発揮されていました。"
            f"これらの強みは、実際の災害対応においても即戦力となる重要な資質です。"
        )
    else:
        strength_comment = (
            f"全体を通じて、基本的な対応の方向性は概ね正しく捉えられており、"
            f"今後の経験と学習によって各コンピテンシーを着実に伸ばしていくことができます。"
        )

    # ③ シーン別の振り返り
    scene_lines = []
    for s in ordered_scenes:
        sp = scene_scores[s]["pct"]
        if sp >= 75:
            scene_lines.append(f"{s}（{sp}%）では特に安定した対応が見られました")
        elif sp >= 50:
            scene_lines.append(f"{s}（{sp}%）では全体的にバランスの取れた回答でした")
        else:
            scene_lines.append(f"{s}（{sp}%）では状況の複雑さに対する対応に改善の余地があります")

    if scene_lines:
        scene_comment = "シーン別に振り返ると、" + "。また、".join(scene_lines) + "。"
    else:
        scene_comment = ""

    # ④ 成長への期待（前向きに締める）
    if grow_comps:
        grow_names = "・".join(f"「{c}」" for c, _ in grow_comps[:2])
        growth_comment = (
            f"今後は{grow_names}の領域をさらに深めることで、より複雑な状況でも"
            f"的確な判断ができるようになるでしょう。特に、情報の不確実性が高い局面での"
            f"優先順位づけや、複数の関係者を巻き込んだ調整力を磨いていくことが次のステップとなります。"
            f"今回の試験で得た気づきを日々の業務や訓練に活かしながら、引き続き成長を続けてください。"
        )
    else:
        growth_comment = (
            f"全体的に非常に高い水準を維持しており、今後はさらに複雑・高度なシナリオへの対応力や、"
            f"組織全体を俯瞰したリーダーシップの発揮を目指していただければと思います。"
            f"今回の結果に満足せず、常に学び続ける姿勢がさらなる高みへと導いてくれるでしょう。"
        )

    return "\n\n".join(filter(None, [intro, strength_comment, scene_comment, growth_comment]))


SCENE_ORDER = ["シーン1", "シーン2", "シーン3"]


@app.route("/report/<session_id>/<examinee_id>")
def report(session_id, examinee_id):
    summary_path = RESULTS_DIR / session_id / "summary.json"
    if not summary_path.exists():
        return "レポートが見つかりません", 404
    with open(summary_path, encoding="utf-8") as f:
        results = json.load(f)
    examinee = next((r for r in results if str(r["id"]) == str(examinee_id)), None)
    if not examinee:
        return "受験者が見つかりません", 404
    now = datetime.date.today().strftime("%Y年%m月%d日")
    genre_stats  = calc_genre_stats(results, examinee)
    scene_scores = calc_scene_scores(examinee)
    overall_comment = build_overall_comment(examinee, scene_scores)

    # シーン順に並んだ問題リスト（グループ化用）
    answers_by_scene = {}
    for ans in examinee.get("answers", []):
        s = ans.get("question_genre", "その他")
        answers_by_scene.setdefault(s, []).append(ans)
    scene_order = [s for s in SCENE_ORDER if s in answers_by_scene] + \
                  [s for s in answers_by_scene if s not in SCENE_ORDER]

    return render_template(
        "report.html",
        examinee=examinee, session_id=session_id, now=now,
        genre_stats=genre_stats, scene_scores=scene_scores,
        overall_comment=overall_comment,
        answers_by_scene=answers_by_scene, scene_order=scene_order,
    )


@app.route("/report/<session_id>/<examinee_id>/download")
def download_report(session_id, examinee_id):
    summary_path = RESULTS_DIR / session_id / "summary.json"
    if not summary_path.exists():
        return "レポートが見つかりません", 404
    with open(summary_path, encoding="utf-8") as f:
        results = json.load(f)
    examinee = next((r for r in results if str(r["id"]) == str(examinee_id)), None)
    if not examinee:
        return "受験者が見つかりません", 404
    scene_scores = calc_scene_scores(examinee)
    overall_comment = build_overall_comment(examinee, scene_scores)
    docx_path = RESULTS_DIR / session_id / f"report_{examinee_id}.docx"
    generate_word_report(examinee, str(docx_path),
                         scene_scores=scene_scores, overall_comment=overall_comment)
    return send_file(str(docx_path), as_attachment=True,
                     download_name=f"採点レポート_{examinee['name']}.docx",
                     mimetype="application/vnd.openxmlformats-officedocument.wordprocessingml.document")


@app.route("/report/<session_id>/<examinee_id>/download/pdf")
def download_report_pdf(session_id, examinee_id):
    summary_path = RESULTS_DIR / session_id / "summary.json"
    if not summary_path.exists():
        return "レポートが見つかりません", 404
    with open(summary_path, encoding="utf-8") as f:
        results = json.load(f)
    examinee = next((r for r in results if str(r["id"]) == str(examinee_id)), None)
    if not examinee:
        return "受験者が見つかりません", 404

    now = datetime.date.today().strftime("%Y年%m月%d日")
    genre_stats  = calc_genre_stats(results, examinee)
    scene_scores = calc_scene_scores(examinee)
    overall_comment = build_overall_comment(examinee, scene_scores)
    answers_by_scene = {}
    for ans in examinee.get("answers", []):
        s = ans.get("question_genre", "その他")
        answers_by_scene.setdefault(s, []).append(ans)
    scene_order = [s for s in SCENE_ORDER if s in answers_by_scene] + \
                  [s for s in answers_by_scene if s not in SCENE_ORDER]
    html_string = render_template(
        "report.html",
        examinee=examinee, session_id=session_id, now=now,
        genre_stats=genre_stats, scene_scores=scene_scores,
        overall_comment=overall_comment,
        answers_by_scene=answers_by_scene, scene_order=scene_order,
    )
    # CSSとフォントをインライン化して外部リクエストをゼロにする
    static_dir = Path(__file__).parent / "static"
    def _read_text(path):
        with open(path, encoding="utf-8") as f: return f.read()
    def _b64(path):
        import base64
        with open(path, "rb") as f: return base64.b64encode(f.read()).decode()

    bs_css    = _read_text(static_dir / "css" / "bootstrap.min.css")
    icons_css = _read_text(static_dir / "css" / "bootstrap-icons.css")
    woff2_b64 = _b64(static_dir / "fonts" / "bootstrap-icons.woff2")
    woff_b64  = _b64(static_dir / "fonts" / "bootstrap-icons.woff")
    icons_css = icons_css.replace(
        'url(../fonts/bootstrap-icons.woff2?1bb88866b4085542c8ed5fb61b9393dd")',
        f'url("data:font/woff2;base64,{woff2_b64}")'
    ).replace(
        'url(../fonts/bootstrap-icons.woff?1bb88866b4085542c8ed5fb61b9393dd")',
        f'url("data:font/woff;base64,{woff_b64}")'
    )
    inline_styles = f"<style>{bs_css}\n{icons_css}</style>"
    # <link rel="stylesheet"> を置換
    import re as _re
    html_string = _re.sub(
        r'<link[^>]+bootstrap[^>]+\.css[^>]+>', "", html_string)
    html_string = html_string.replace("</head>", f"{inline_styles}\n</head>", 1)
    try:
        browser = _get_pw_browser()
        page = browser.new_page()
        page.set_content(html_string, wait_until="load", timeout=60000)
        pdf_bytes = page.pdf(
            format="A4",
            print_background=True,
            margin={"top": "15mm", "bottom": "15mm",
                    "left": "15mm", "right": "15mm"},
        )
        page.close()
    except Exception as e:
        app.logger.error(f"PDF generation error: {e}")
        return f"PDF生成に失敗しました: {e}", 500

    # 初期表示ズームを150%に設定
    reader = _PdfReader(io.BytesIO(pdf_bytes))
    writer = _PdfWriter()
    writer.append(reader)
    first_page = writer.pages[0]
    writer._root_object[NameObject("/OpenAction")] = ArrayObject([
        first_page.indirect_reference,
        NameObject("/XYZ"),
        NullObject(),
        NullObject(),
        FloatObject(1.5),
    ])
    out = io.BytesIO()
    writer.write(out)
    pdf_bytes = out.getvalue()

    return send_file(
        io.BytesIO(pdf_bytes),
        as_attachment=True,
        download_name=f"採点レポート_{examinee['name']}.pdf",
        mimetype="application/pdf",
    )


@app.route("/sessions")
def sessions_list():
    """採点済みセッション一覧"""
    sessions = []
    for summary_path in sorted(RESULTS_DIR.glob("*/summary.json"),
                                key=lambda p: p.stat().st_mtime, reverse=True):
        session_id = summary_path.parent.name
        try:
            with open(summary_path, encoding="utf-8") as f:
                results = json.load(f)
            if not results:
                continue
            graded_at = datetime.datetime.fromtimestamp(
                summary_path.stat().st_mtime).strftime("%Y年%m月%d日 %H:%M")
            genres = sorted({r.get("genre", "") for r in results if r.get("genre")})
            avg_pct = round(sum(r["percentage"] for r in results) / len(results), 1)
            sessions.append({
                "session_id": session_id,
                "graded_at":  graded_at,
                "count":      len(results),
                "genres":     genres,
                "avg_pct":    avg_pct,
            })
        except Exception:
            continue
    return render_template("sessions.html", sessions=sessions)


@app.route("/results/<session_id>")
def results_list(session_id):
    summary_path = RESULTS_DIR / session_id / "summary.json"
    if not summary_path.exists():
        return "結果が見つかりません", 404
    with open(summary_path, encoding="utf-8") as f:
        results = json.load(f)
    competency_cols = results[0].get("competency_cols", []) if results else []
    genres = sorted({r.get("genre", "") for r in results if r.get("genre")})
    # 全体コンピテンシー平均
    comp_averages = {}
    for c in competency_cols:
        rates = [r["comp_rates"].get(c, 0) for r in results]
        comp_averages[c] = round(sum(rates) / len(rates), 1) if rates else 0
    genre_summaries = calc_genre_summaries(results, competency_cols) if genres else {}
    return render_template("results.html", results=results, session_id=session_id,
                           competency_cols=competency_cols, genres=genres,
                           comp_averages=comp_averages, genre_summaries=genre_summaries)


@app.route("/exam/<exam_id>/template/<group_name>")
def download_template(exam_id, group_name):
    """班別回答テンプレートのダウンロード"""
    tpl_path = BASE_DIR / "static" / "templates" / f"回答テンプレート_{group_name}.xlsx"
    if not tpl_path.exists():
        return "テンプレートが見つかりません", 404
    return send_file(str(tpl_path), as_attachment=True,
                     download_name=f"回答テンプレート_{group_name}.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


@app.route("/exam/<exam_id>/template/all")
def download_template_all(exam_id):
    tpl_path = BASE_DIR / "static" / "templates" / "回答記入テンプレート_全班.xlsx"
    if not tpl_path.exists():
        return "テンプレートが見つかりません", 404
    return send_file(str(tpl_path), as_attachment=True,
                     download_name="回答記入テンプレート_全班.xlsx",
                     mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")


if __name__ == "__main__":
    app.run(debug=True, port=5050)
