from pathlib import Path
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime


def set_cell_bg(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hex_color)
    tcPr.append(shd)


def rgb(hex_color):
    h = hex_color.lstrip("#")
    return RGBColor(*bytes.fromhex(h))


SCENE_ORDER = ["シーン1", "シーン2", "シーン3"]


def generate_word_report(examinee: dict, output_path: str,
                         scene_scores: dict = None, overall_comment: str = ""):
    doc = Document()
    for section in doc.sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2.5)
        section.right_margin = Cm(2.5)

    PRIMARY = "1A3A5C"
    comp_cols = examinee.get("competency_cols", [])

    # ── タイトル ──────────────────────────────────────────────────────────────
    t = doc.add_paragraph()
    t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = t.add_run("防災訓練認定試験　個人採点レポート")
    r.font.size = Pt(18); r.font.bold = True; r.font.color.rgb = rgb(PRIMARY)
    doc.add_paragraph()

    # ── 受験者情報 ─────────────────────────────────────────────────────────────
    info = doc.add_table(rows=2, cols=4)
    info.style = "Table Grid"
    labels = ["氏名", "所属部署", "ジャンル", "受験日"]
    values = [
        examinee["name"], examinee.get("department", ""),
        examinee.get("genre", ""), datetime.date.today().strftime("%Y年%m月%d日"),
    ]
    for i, (lbl, val) in enumerate(zip(labels, values)):
        row = info.rows[i // 2]
        ch = row.cells[(i % 2) * 2]
        cv = row.cells[(i % 2) * 2 + 1]
        ch.text = lbl; cv.text = str(val)
        set_cell_bg(ch, PRIMARY)
        for run in ch.paragraphs[0].runs:
            run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            run.font.bold = True
    doc.add_paragraph()

    # ── 総合スコア ─────────────────────────────────────────────────────────────
    sp = doc.add_paragraph()
    sp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sr = sp.add_run(
        f"総合得点: {examinee['total_score']} / {examinee['total_max']} 点"
        f"　（得点率 {examinee['percentage']}%）"
    )
    sr.font.size = Pt(14); sr.font.bold = True
    sr.font.color.rgb = rgb(PRIMARY)
    doc.add_paragraph()

    # ── シーン別得点（コンピテンシー内訳付き） ────────────────────────────────────
    if scene_scores:
        h2 = doc.add_heading("シーン別得点", level=2)
        for r in h2.runs: r.font.color.rgb = rgb(PRIMARY)

        ordered_scenes = [s for s in SCENE_ORDER if s in scene_scores] + \
                         [s for s in scene_scores if s not in SCENE_ORDER]
        for s in ordered_scenes:
            ss = scene_scores[s]
            pct = ss["pct"]
            bg_scene = "D4EDDA" if pct >= 75 else ("FFF3CD" if pct >= 50 else "F8D7DA")

            # シーン小見出し行
            scene_tbl = doc.add_table(rows=1, cols=2)
            scene_tbl.style = "Table Grid"
            scene_tbl.rows[0].cells[0].text = s
            scene_tbl.rows[0].cells[1].text = f"{ss['total']} / {ss['max']}点　({pct}%)"
            set_cell_bg(scene_tbl.rows[0].cells[0], PRIMARY)
            set_cell_bg(scene_tbl.rows[0].cells[1], bg_scene)
            for run in scene_tbl.rows[0].cells[0].paragraphs[0].runs:
                run.font.bold = True; run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            for run in scene_tbl.rows[0].cells[1].paragraphs[0].runs:
                run.font.bold = True

            # コンピテンシー内訳
            comp_bd = ss.get("comp_breakdown", {})
            if comp_bd:
                comp_tbl = doc.add_table(rows=1 + len(comp_bd), cols=3)
                comp_tbl.style = "Table Grid"
                for hdr, txt in zip(comp_tbl.rows[0].cells, ["コンピテンシー", "得点", "達成率"]):
                    hdr.text = txt; set_cell_bg(hdr, "E8EEF5")
                    for run in hdr.paragraphs[0].runs:
                        run.font.bold = True
                for i, (c, cb) in enumerate(comp_bd.items()):
                    row = comp_tbl.rows[i + 1]
                    row.cells[0].text = c
                    row.cells[1].text = f"{cb['total']} / {cb['max']}点"
                    row.cells[2].text = f"{cb['pct']}%"
                    bg = "D4EDDA" if cb["pct"] >= 75 else ("FFF3CD" if cb["pct"] >= 50 else "F8D7DA")
                    set_cell_bg(row.cells[2], bg)
            doc.add_paragraph()

    # ── コンピテンシー別達成率 ───────────────────────────────────────────────────
    if comp_cols:
        h2 = doc.add_heading("コンピテンシー別達成率", level=2)
        for r in h2.runs: r.font.color.rgb = rgb(PRIMARY)

        comp_tbl = doc.add_table(rows=1 + len(comp_cols), cols=3)
        comp_tbl.style = "Table Grid"
        for hdr, txt in zip(comp_tbl.rows[0].cells, ["コンピテンシー", "得点", "達成率"]):
            hdr.text = txt; set_cell_bg(hdr, PRIMARY)
            for run in hdr.paragraphs[0].runs:
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); run.font.bold = True
        for i, c in enumerate(comp_cols):
            row = comp_tbl.rows[i + 1]
            row.cells[0].text = c
            row.cells[1].text = f"{examinee['comp_totals'].get(c, 0)} / {examinee['comp_max'].get(c, 0)}"
            rate = examinee["comp_rates"].get(c, 0)
            row.cells[2].text = f"{rate}%"
            bg = "D4EDDA" if rate >= 75 else ("FFF3CD" if rate >= 50 else "F8D7DA")
            set_cell_bg(row.cells[2], bg)
        doc.add_paragraph()

    # ── 総合評価 ───────────────────────────────────────────────────────────────
    if overall_comment:
        h2 = doc.add_heading("総合評価", level=2)
        for r in h2.runs: r.font.color.rgb = rgb(PRIMARY)
        p = doc.add_paragraph(overall_comment)
        p.style.font.size = Pt(10)
        doc.add_paragraph()

    # ── シーン別・問題別採点結果 ─────────────────────────────────────────────────
    h2 = doc.add_heading("問題別採点結果", level=2)
    for r in h2.runs: r.font.color.rgb = rgb(PRIMARY)

    # シーン別にグループ化
    answers_by_scene = {}
    for ans in examinee.get("answers", []):
        s = ans.get("question_genre", "その他")
        answers_by_scene.setdefault(s, []).append(ans)
    ordered_scenes = [s for s in SCENE_ORDER if s in answers_by_scene] + \
                     [s for s in answers_by_scene if s not in SCENE_ORDER]

    q_num = 0
    for scene in ordered_scenes:
        scene_ans_list = answers_by_scene[scene]
        s_total = sum(sum(a.get("competency_scores", {}).values()) for a in scene_ans_list)
        s_max   = sum(len(a.get("competency_scores", {})) * 3 for a in scene_ans_list)
        s_pct   = round(s_total / s_max * 100, 1) if s_max > 0 else 0

        # シーン見出し
        sh = doc.add_heading(f"{scene}　{s_total}/{s_max}点 ({s_pct}%)", level=3)
        for r in sh.runs: r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
        sh.paragraph_format.space_before = Pt(6)
        # 背景色をシーン見出しに付けるため shading
        shPr = sh._p.get_or_add_pPr()

        for ans in scene_ans_list:
            q_num += 1
            comp_scores = ans.get("competency_scores", {})
            total_q = sum(comp_scores.values())
            max_q   = len(comp_scores) * 3
            score_str = "  ".join(f"{c}: {s}/3点" for c, s in comp_scores.items())

            # 問タイトル
            qp = doc.add_paragraph()
            qr = qp.add_run(f"問{q_num}【{ans['question_type']}】　{ans['question_text'][:80]}")
            qr.font.bold = True; qr.font.size = Pt(10)

            rows_data = [
                ("受験者の回答", ans.get("answer_text") or "（無回答）"),
                ("得点", f"{total_q} / {max_q}点　│　{score_str}"),
                ("採点コメント", ans.get("feedback", "")),
                ("良かった点", "、".join(p for p in ans.get("key_points_achieved", []) if p) or "なし"),
                ("不足点",   "、".join(p for p in ans.get("key_points_missed", []) if p) or "なし"),
                ("改善アドバイス", ans.get("improvement_advice") or "—"),
            ]
            if ans.get("forced_zero"):
                rows_data.insert(1, ("強制0点", ans.get("forced_zero_reason", "")))

            tbl = doc.add_table(rows=len(rows_data), cols=2)
            tbl.style = "Table Grid"
            for r_idx, (label, val) in enumerate(rows_data):
                row = tbl.rows[r_idx]
                row.cells[0].text = label; row.cells[1].text = str(val)
                set_cell_bg(row.cells[0], "E8EEF5")
                for run in row.cells[0].paragraphs[0].runs:
                    run.font.bold = True
                if label == "得点" and max_q > 0:
                    bg = "D4EDDA" if total_q / max_q >= 0.7 else ("FFF3CD" if total_q / max_q >= 0.4 else "F8D7DA")
                    set_cell_bg(row.cells[1], bg)
                if label == "強制0点":
                    set_cell_bg(row.cells[1], "F8D7DA")
            doc.add_paragraph()

    # ── フッター ───────────────────────────────────────────────────────────────
    fp = doc.add_paragraph()
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = fp.add_run("本レポートは危機管理室 防災訓練認定試験システムにより自動生成されました")
    fr.font.size = Pt(8); fr.font.color.rgb = RGBColor(0x88, 0x88, 0x88)

    doc.save(output_path)
