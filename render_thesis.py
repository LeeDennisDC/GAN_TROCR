"""Render the detailed TXT manuscript and evidence-based figures for review.

This does not edit HWP files, train models, or change evaluation outputs.
"""

import csv
import hashlib
import html
import json
import re
from pathlib import Path

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import font_manager
import numpy as np
from PIL import Image

ROOT = Path(__file__).resolve().parents[1]
TEXT = ROOT / "docs/논문_상세본문.txt"
FIGURES = ROOT / "docs/thesis_figures"
OUTPUT = ROOT / "outputs/thesis_render"


def read_csv(path):
    with path.open(encoding="utf-8-sig") as file:
        return list(csv.DictReader(file))


def save(fig, name):
    fig.savefig(FIGURES / (name + ".png"), dpi=200, bbox_inches="tight", facecolor="white")
    plt.close(fig)


def diagram(name, labels, caption):
    fig, ax = plt.subplots(figsize=(8, max(3.5, len(labels) * .85)))
    ax.set_xlim(0, 1)
    ax.set_ylim(0, len(labels))
    for i, label in enumerate(labels):
        y = len(labels) - i - .8
        ax.add_patch(plt.Rectangle((.08, y), .84, .6, facecolor="#edf4fb", edgecolor="#315b80"))
        ax.text(.5, y + .3, label, ha="center", va="center", fontsize=11)
        if i < len(labels) - 1:
            ax.annotate("", xy=(.5, y - .35), xytext=(.5, y), arrowprops={"arrowstyle": "->"})
    ax.set_title(caption, fontsize=12, pad=15)
    ax.axis("off")
    save(fig, name)


def figures():
    FIGURES.mkdir(parents=True, exist_ok=True)
    font_manager.fontManager.addfont("C:/Windows/Fonts/malgun.ttf")
    plt.rcParams.update({"font.family": "Malgun Gothic", "axes.unicode_minus": False, "font.size": 10})
    diagram("fig3_1", ["기준 글자 185개 · 2,475장 → GAN 학습", "문자 조건 + 잠재 벡터 → 생성 이미지",
                      "출처별 검수 · OCR 보조 선별 → 문자별 생성 수 일치", "기준 + 생성 + 문헌 102줄 → KR-TROCR 학습",
                      "고정 평가 영역 39개 → 순수 OCR 출력", "모델별 TXT 저장 · CER 비교"], "전체 연구 흐름 (페이지 자동 검출은 미평가)")
    diagram("fig3_2", ["z(128) + 문자 임베딩(32) = 160차원", "전결합 → 256×4×4",
                      "전치합성곱 → 128×8×8 → 64×16×16", "전치합성곱 → 32×32×32 → 1×64×64 (Tanh)",
                      "critic: 합성곱 → 256차원 특징 h(x)", "점수 = 선형 점수 + h(x)와 문자 임베딩의 내적"], "B0 · 가중치 0 대조군 · B2의 공통 네트워크")
    diagram("fig3_3", ["같은 문자 c + 두 잠재 벡터 z1, z2", "연결된 배치에서 G(z1,c), G(z2,c) 생성",
                      "2배 · 4배 평균 풀링 → 두 출력 거리의 평균", "출력 거리 ÷ max(잠재 거리, 10^(-6))",
                      "상한 0.10 적용 → 음수 평균 다양성 손실", "시간 가중치 λ(t)를 곱하여 적대적 손실에 추가"], "B2 목적 함수의 계산 경로")
    fig, ax = plt.subplots(figsize=(8, 3.8))
    epochs = np.arange(1, 601)
    weight = .01 * np.clip((epochs - 150) / 150, 0, 1)
    ax.plot(epochs, weight, color="#b34923", lw=2)
    ax.axvline(150, color="gray", ls="--"); ax.axvline(300, color="gray", ls="--")
    ax.set(xlabel="GAN epoch", ylabel="다양성 가중치 λ(t)", xlim=(1, 600), ylim=(0, .011))
    ax.grid(alpha=.2); fig.tight_layout(); save(fig, "fig3_4")
    fig, ax = plt.subplots(figsize=(8, 3.5))
    for i in range(16):
        x, y = i % 8, 1 - i // 8
        color = "#bd6047" if i < 4 else "#467f9c"
        ax.add_patch(plt.Rectangle((x, y), .92, .75, color=color))
        ax.text(x + .46, y + .37, "문헌" if i < 4 else "글자", color="white", ha="center", va="center")
    ax.set(xlim=(-.1, 8), ylim=(-.1, 2))
    ax.set_title("업데이트 시도당 문헌 4개 + 글자 12개 (실제 위치는 무작위)")
    ax.axis("off"); save(fig, "fig3_5")
    chars = ("가", "나", "개", "겨", "교", "꾸", "긔", "희")
    conditions = (("b0_baseline", "B0"), ("b2_control", "가중치 0 대조군"), ("b2_scheduled", "B2"))
    fig, axes = plt.subplots(len(chars), 3, figsize=(12, 11))
    for i, char in enumerate(chars):
        for j, (folder, label) in enumerate(conditions):
            paths = sorted((ROOT / "data/generated" / folder / char).glob("*.png"))[:6]
            arrays = []
            for path in paths:
                with Image.open(path) as image:
                    arrays.append(np.asarray(image.convert("L")))
            axes[i, j].imshow(np.concatenate(arrays, axis=1), cmap="gray", vmin=0, vmax=255)
            axes[i, j].axis("off")
            if i == 0: axes[i, j].set_title(label)
            if j == 0: axes[i, j].text(-.07, .5, char, transform=axes[i, j].transAxes, ha="right", va="center", fontsize=13)
    fig.suptitle("선별 전 저장 이미지에서 파일명 순 첫 6장 (대표성·정답 보장 없음)")
    fig.tight_layout(); save(fig, "fig4_1")
    (FIGURES / "fig4_2.png").write_bytes(
        (ROOT / "data/evaluation/recognition_rois/page01_roi_overlay.png").read_bytes())
    all_metrics = []
    for directory in ("ocr_pilot_comparison", "ocr_historical_comparison", "ocr_hist25_comparison"):
        all_metrics.append({r["model"]: r for r in read_csv(ROOT / "outputs" / directory / "summary.csv")})
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    colors = ("#626b73", "#247ba0", "#bd6047")
    for metric, ax in zip(("strict", "no_space"), axes):
        for condition, label, color in zip(("d0", "control", "b2"), ("D0", "대조군", "B2"), colors):
            names = (f"ocr_{condition}", f"ocr_{condition}_historical", f"ocr_{condition}_hist25")
            values = [float(dataset[name][metric + "_CER"]) * 100 for dataset, name in zip(all_metrics, names)]
            ax.plot(range(3), values, marker="o", label=label, color=color)
        ax.set_xticks(range(3), ["글자", "문헌 추가", "문헌 25%"])
        ax.set(ylim=(0, 100), ylabel="CER (%)", title="공백 포함" if metric == "strict" else "공백 제외")
        ax.grid(alpha=.2); ax.legend()
    fig.tight_layout(); save(fig, "fig4_3")
    latest = all_metrics[-1]
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    for metric, ax in zip(("strict", "no_space"), axes):
        bottom = np.zeros(3)
        for kind, color, label in (("S", "#547aa5", "치환"), ("D", "#bd6047", "삭제"), ("I", "#b8a35c", "삽입")):
            values = np.array([int(latest[f"ocr_{c}_hist25"][metric + "_" + kind]) for c in ("d0", "control", "b2")])
            ax.bar(["D0", "대조군", "B2"], values, bottom=bottom, label=label, color=color)
            bottom += values
        ax.set(ylabel="편집 오류 수", ylim=(0, 650), title="공백 포함 (N=837)" if metric == "strict" else "공백 제외 (N=662)")
        ax.legend()
    fig.tight_layout(); save(fig, "fig4_4")
    predictions = read_csv(ROOT / "outputs/ocr_hist25_comparison/predictions.csv")
    target = "page01_line03"
    roi = next(r for r in read_csv(ROOT / "data/evaluation/recognition_rois/manifest.csv") if r["region_id"] == target)
    fig, ax = plt.subplots(figsize=(10, 4.2))
    with Image.open(ROOT / roi["image_path"]) as image:
        ax.imshow(image, extent=(0, 1, .58, .92), aspect="auto")
    ax.text(0, .46, "참조: " + roi["text"], fontsize=12)
    for i, condition in enumerate(("d0", "control", "b2")):
        row = next(r for r in predictions if r["model"] == f"ocr_{condition}_hist25" and r["region_id"] == target)
        ax.text(0, .32 - .12 * i, condition + ": " + row["prediction"], fontsize=12)
    ax.set(xlim=(0, 1), ylim=(-.08, 1)); ax.axis("off")
    fig.tight_layout(); save(fig, "fig4_5")
    b3 = read_csv(ROOT / "outputs/ocr_b3_common_comparison/summary.csv")
    names = ["D0 참고", "대조군", "B2", "B3-S"]
    fig, axes = plt.subplots(2, 2, figsize=(10, 7))
    for column, metric in enumerate(("strict", "no_space")):
        values = [float(row[metric + "_CER"]) * 100 for row in b3]
        ax = axes[0, column]
        ax.bar(names, values, color=("#626b73", "#247ba0", "#bd6047", "#7869a1"))
        ax.set(ylim=(0, 100), ylabel="CER (%)",
               title="공백 포함" if metric == "strict" else "공백 제외")
        for index, value in enumerate(values):
            ax.text(index, value + 1.5, f"{value:.2f}", ha="center", fontsize=10)
        ax = axes[1, column]
        bottom = np.zeros(len(b3))
        for key, color, label in (("S", "#547aa5", "치환"), ("D", "#bd6047", "삭제"),
                                   ("I", "#b8a35c", "삽입")):
            counts = np.array([int(row[metric + "_" + key]) for row in b3])
            ax.bar(names, counts, bottom=bottom, color=color, label=label)
            bottom += counts
        ax.set(ylim=(0, 650), ylabel="편집 오류 수")
        ax.legend()
    fig.suptitle("B3-S 공통 수량 비교 — 생성 1,337장/조건, 문헌 표본 25%")
    fig.tight_layout(); save(fig, "fig4_6")
    classifier_dir = ROOT / "models/glyph_classifier_b3c"
    history = read_csv(classifier_dir / "metrics.csv")
    result = json.loads((classifier_dir / "results.json").read_text(encoding="utf-8"))
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    epochs = [int(row["epoch"]) for row in history]
    for key, label, color in (("train_macro_accuracy", "학습 중 집계", "#247ba0"),
                               ("validation_macro_accuracy", "검증", "#bd6047")):
        axes[0].plot(epochs, [float(row[key]) * 100 for row in history], label=label, color=color)
    axes[0].axvline(result["selected_epoch"], color="#777", linestyle=":", label="선택 epoch 40")
    axes[0].set(ylim=(0, 100), xlabel="Epoch", ylabel="Macro 정확도 (%)", title="출처 분리 학습·검증")
    axes[0].legend(fontsize=8)
    values = [result[split]["macro_accuracy"] * 100 for split in ("validation", "holdout")]
    axes[1].bar(["검증", "확인용 1회"], values, color=("#bd6047", "#7869a1"))
    axes[1].axhline(95, color="#777", linestyle="--", label="사전 기준 95%")
    for index, value in enumerate(values):
        axes[1].text(index, value + 2, f"{value:.2f}%", ha="center")
    axes[1].set(ylim=(0, 100), ylabel="Macro 정확도 (%)", title="학습 후 선택 가중치 평가")
    axes[1].legend(fontsize=8)
    fig.tight_layout(); save(fig, "fig4_7")
    q1 = json.loads((ROOT / "models/glyph_classifier_spatial_v2/results.json").read_text(encoding="utf-8"))
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    values = [q1["q0_saved_validation_macro_accuracy"] * 100, q1["validation"]["macro_accuracy"] * 100]
    axes[0].bar(["Q0: 1×1", "Q1: 2×2"], values, color=("#626b73", "#247ba0"))
    for index, value in enumerate(values):
        axes[0].text(index, value + 2, f"{value:.2f}%", ha="center")
    axes[0].axhline(95, linestyle="--", color="#777", label="사전 기준 95%")
    axes[0].set(ylim=(0, 100), ylabel="Macro 정확도 (%)", title="같은 개발용 검증 356장")
    axes[0].legend(fontsize=8)
    axes[1].bar(["오답→정답", "정답→오답"], [q1["fixed_images"], q1["regressed_images"]],
                color=("#247ba0", "#bd6047"))
    for index, value in enumerate((q1["fixed_images"], q1["regressed_images"])):
        axes[1].text(index, value + 2, str(value), ha="center")
    axes[1].set(ylim=(0, 140), ylabel="이미지 수", title="Q0→Q1의 짝 비교")
    fig.tight_layout(); save(fig, "fig4_8")
    clean = json.loads((ROOT / "outputs/gan_classifier_clean_comparison/verification.json").read_text(encoding="utf-8"))
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    values = [row["validation_macro_accuracy"] * 100 for row in clean["summary"]]
    axes[0].bar(["정정 Q1", "정정 Q2"], values, color=("#626b73", "#247ba0"))
    for index, value in enumerate(values):
        axes[0].text(index, value+1, f"{value:.2f}%", ha="center")
    axes[0].axhline(95, color="#777", linestyle="--", label="사전 기준 95%")
    axes[0].set(ylim=(0, 105), ylabel="Macro 정확도 (%)", title="같은 학습 1,747장·검증 356장")
    axes[0].legend(loc="lower right", fontsize=8)
    counts = [clean["paired_counts"][key] for key in ("fixed", "regressed")]
    axes[1].bar(["오답→정답", "정답→오답"], counts, color=("#247ba0", "#bd6047"))
    for index, value in enumerate(counts):
        axes[1].text(index, value+1, str(value), ha="center")
    axes[1].set(ylim=(0, 100), ylabel="이미지 수", title="정정 Q1→Q2의 짝 비교")
    fig.tight_layout(); save(fig, "fig4_9")

    results = read_csv(ROOT / "outputs/ocr_b3c_common_comparison/summary.csv")
    names = ["대조군", "B2", "B3-C"]
    fig, axes = plt.subplots(1, 2, figsize=(10, 4))
    x = np.arange(3)
    axes[0].bar(x-.18, [float(r["strict_CER"])*100 for r in results], .36, label="공백 포함")
    axes[0].bar(x+.18, [float(r["no_space_CER"])*100 for r in results], .36, label="공백 제외")
    axes[0].set(xticks=x, xticklabels=names, ylim=(0, 100), ylabel="CER (%)", title="정정 원본·생성 각 1,522장")
    axes[0].legend(fontsize=8)
    bottom = np.zeros(3)
    for key, label in (("S", "치환"), ("D", "삭제"), ("I", "삽입")):
        values = np.array([int(r["no_space_" + key]) for r in results])
        axes[1].bar(x, values, bottom=bottom, label=label)
        bottom += values
    for i, value in enumerate(bottom):
        axes[1].text(i, value+5, str(int(value)), ha="center")
    axes[1].set(xticks=x, xticklabels=names, ylim=(0, 550), ylabel="편집 오류 수", title="공백 제외·정답 662자")
    axes[1].legend(fontsize=8)
    fig.tight_layout(); save(fig, "fig4_10")

    diagnostic = json.loads((ROOT / "outputs/gan_b3_c_comparison/gan_diagnostics.json").read_text(encoding="utf-8"))["runs"]
    selection = json.loads((ROOT / "data/manifests/ocr/b3c_common/protocol.json").read_text(encoding="utf-8"))["review_counts"]
    fig, axes = plt.subplots(1, 3, figsize=(10, 3.5))
    for axis, values, title in zip(axes,
            ([r["final_training_character_ce"] for r in diagnostic], [selection[k]["사용"] for k in ("control", "b2", "b3c")],
             [r["macro_mean_pairwise_mae"] for r in diagnostic]),
            ("학습 중 Q2 CE", "OCR 자동 사용 후보", "선별 전 픽셀 MAE")):
        axis.bar(names, values, color=("#777777", "#247ba0", "#bd6047"))
        axis.set_title(title, fontsize=10)
        axis.set_ylim(bottom=0)
    fig.suptitle("생성 진단의 변화는 독립 OCR 정확도를 의미하지 않음", fontsize=10)
    fig.tight_layout(); save(fig, "fig4_11")


def figure(name, caption, source=None):
    path = source or FIGURES / (name + ".png")
    return f'<figure><img src="{path.as_uri()}"><figcaption>{html.escape(caption)}</figcaption></figure>'


def render():
    OUTPUT.mkdir(parents=True, exist_ok=True)
    figures()
    text = TEXT.read_text(encoding="utf-8")
    additions = {
        "3.2 근대 국어 손글씨 데이터셋 구축": [figure("fig3_1", "그림 3-1. 전체 시스템과 자료 출처의 흐름")],
        "3.4 생성 데이터 기반 OCR 학습 및 적용 방법": [figure("fig3_2", "그림 3-2. 공통 생성기와 critic 구조"), figure("fig3_3", "그림 3-3. B2 다양성 목적의 계산"), figure("fig3_4", "그림 3-4. 지연·선형 증가 가중치")],
        "IV. 실험 및 결과 분석": [figure("fig3_5", "그림 3-5. 누적 16개에서 문헌 25% 할당")],
        "4.4 GAN 데이터셋에 따른 OCR 모델별 학습 성능 비교": [figure("fig4_1", "그림 4-1. 고정 문자별 생성 표본 비교"), figure("fig4_2", "그림 4-2. 수동 평가 영역 표시 예시 — 자동 검출 결과 아님")],
        "문자 보존용 분류기의 사전 검증 결과": [figure("fig4_3", "그림 4-3. 동일 평가 자료에서 실험 단계별 CER"), figure("fig4_4", "그림 4-4. 문헌 25% 조건의 오류 유형"), figure("fig4_5", "그림 4-5. 같은 영역에 대한 보정 없는 인식 원문"), figure("fig4_6", "그림 4-6. 생성 1,337장 공통 수량 비교의 CER와 오류 유형")],
        "위치 정보를 남긴 Q1의 개발용 비교": [figure("fig4_7", "그림 4-7. 소형 분류기의 훈련·검증 추이와 확인용 정확도 — 문헌 OCR 정확도 아님")],
        "정정 자료에서 학습 입력 변형을 추가한 Q2 비교": [figure("fig4_8", "그림 4-8. Q0와 Q1의 검증 정확도 및 이미지별 변화 — Q1 확인용 평가는 미수행")],
        "문자 보존 B3-C의 정정 자료 공통 수량 비교": [figure("fig4_9", "그림 4-9. 정정 Q1·Q2의 분류기 개발 비교 — 당시 확인용 평가 미수행")],
        "V. 결론": [figure("fig4_10", "그림 4-10. B3-C 공통 수량 비교의 CER와 오류 유형"), figure("fig4_11", "그림 4-11. B3-C의 학습 문자 손실·자동 선별 후보·픽셀 차이")],
    }
    chunks = ['<!doctype html><html lang="ko"><meta charset="utf-8"><title>학위논문 상세 본문 검토용</title><style>',
              '@page{size:A4;margin:28mm 25mm 25mm;@bottom-center{content:counter(page);font-size:9pt}}',
              'body{font-family:Batang,"바탕","Malgun Gothic",serif;font-size:11pt;line-height:1.8;color:#111}',
              'p{text-align:justify;text-indent:1em;margin:0 0 .8em;orphans:3;widows:3;overflow-wrap:anywhere}',
              'h1{font-size:17pt;line-height:1.5;break-before:page;margin:0 0 2em}h2{font-size:13pt;break-after:avoid;margin:1.8em 0 1em}',
              'h3{break-after:avoid}table{border-collapse:collapse;width:100%;font-size:9pt;line-height:1.5;margin:1em 0 2em;break-inside:avoid}th,td{border:1px solid #999;padding:5px;overflow-wrap:anywhere}thead{display:table-header-group}tr{break-inside:avoid}',
              'figure{break-inside:avoid;margin:1.2em 0 2em;text-align:center}figure img{max-width:100%;max-height:190mm}figcaption{font-size:10pt;text-align:center}',
              '.cover{height:220mm;display:flex;flex-direction:column;justify-content:center;text-align:center}.cover h1{break-before:auto;font-size:21pt}.cover p{text-align:center;text-indent:0}',
              '.formula{white-space:pre-wrap;font-family:Consolas,"Malgun Gothic",monospace;font-size:9pt;line-height:1.7;overflow-wrap:anywhere;text-indent:0}',
              '.notice{font-size:10pt;background:#f7f7f7;padding:12px;border:1px solid #bbb}.list{white-space:pre-line;text-indent:0}',
              '</style><body>']
    blocks = re.split(r"\n\s*\n", text.strip())
    title = blocks.pop(0).splitlines()
    chunks.append('<div class="cover"><h1>' + html.escape(title[0]) + '</h1>' + ''.join('<p>' + html.escape(x) + '</p>' for x in title[1:]) + '<p>HWP 원본을 변경하지 않은 편집 검토용</p></div>')
    tables = 0
    for block in blocks:
        if block in additions: chunks.extend(additions[block])
        if re.fullmatch(r"(?:I|II|III|IV|V)\. .+", block) or block in ("국문초록", "Abstract", "차례", "감사의 글", "참고문헌", "기호") or block.startswith(("표차례 —", "그림차례 —")):
            chunks.append('<h1>' + html.escape(block) + '</h1>')
        elif re.fullmatch(r"\d\.\d .+", block):
            chunks.append('<h2>' + html.escape(block) + '</h2>')
        elif block in ("다양성 비율의 척도와 학습 신호 해석", "문자 보존을 강화하는 확장 목적의 구분",
                       "반복 실험과 불확실성에 대한 설계 원칙", "생성 알고리즘과 OCR 결과 사이의 기여 경로 분석",
                       "B3-S의 완만한 다양성 보상", "B3-S 공통 수량 비교의 결과와 오류 변화",
                       "문자 보존용 분류기의 사전 검증 결과", "위치 정보를 남긴 Q1의 개발용 비교",
                       "정정 자료에서 학습 입력 변형을 추가한 Q2 비교",
                       "고정 Q2 문자 보존 항의 B3-C 예비 구현", "문자 보존 B3-C의 정정 자료 공통 수량 비교",
                       "초기 인식기에서 최종 시스템까지의 성능 변화"):
            chunks.append('<h3>' + html.escape(block) + '</h3>')
        elif block.startswith("표 ") and "\t" in block:
            lines = block.splitlines();chunks.append('<h3>' + html.escape(lines[0]) + '</h3><table><thead>')
            for i, line in enumerate(lines[1:]):
                if i == 1: chunks.append('</thead><tbody>')
                tag = 'th' if i == 0 else 'td'
                chunks.append('<tr>' + ''.join(f'<{tag}>{html.escape(x)}</{tag}>' for x in line.split('\t')) + '</tr>')
            chunks.append('</tbody></table>'); tables += 1
        else:
            kind = 'formula' if re.search(r'\(\d-\d+\)', block) else 'notice' if block.startswith(('[원고', '[제출')) else 'list' if '\n' in block else ''
            chunks.append(f'<p class="{kind}">' + html.escape(block).replace('\n', '<br>') + '</p>')
    chunks.append('</body></html>')
    path = OUTPUT / "thesis_review.html"
    path.write_text('\n'.join(chunks), encoding="utf-8")
    files = [TEXT, *FIGURES.glob('*.png'), *ROOT.glob('*.hwp')]
    for folder in ('ocr_pilot_comparison', 'ocr_historical_comparison', 'ocr_hist25_comparison',
                   'ocr_b3_common_comparison', 'ocr_b3c_common_comparison'):
        files.extend([ROOT / 'outputs' / folder / 'summary.csv', ROOT / 'outputs' / folder / 'evaluation_config.json'])
    files.extend([ROOT / 'outputs/ocr_b3_common_comparison/verification.json',
                  ROOT / 'data/manifests/ocr/b3_common/protocol.json',
                  ROOT / 'models/glyph_classifier_b3c/results.json',
                  ROOT / 'models/glyph_classifier_b3c/metrics.csv',
                  ROOT / 'models/glyph_classifier_b3c/best.pt',
                  ROOT / 'data/manifests/gan_classifier/protocol.json',
                  ROOT / 'outputs/gan_b3_c_preparation/classifier_verification.json',
                  ROOT / 'models/glyph_classifier_spatial_v2/results.json',
                  ROOT / 'models/glyph_classifier_spatial_v2/metrics.csv',
                  ROOT / 'models/glyph_classifier_spatial_v2/best.pt',
                  ROOT / 'data/manifests/gan_classifier_v2/protocol.json',
                  ROOT / 'outputs/gan_classifier_v2_comparison/verification.json',
                  ROOT / 'outputs/gan_classifier_q2_preparation/font_coverage_audit.json',
                  ROOT / 'data/manifests/gan_classifier_clean/protocol.json',
                  ROOT / 'data/manifests/gan_classifier_clean/excluded.csv',
                  ROOT / 'outputs/gan_classifier_clean_comparison/verification.json',
                  ROOT / 'outputs/gan_classifier_clean_comparison/error_analysis.json'])
    for condition in ('q1', 'q2'):
        files.extend(ROOT / 'models' / f'glyph_classifier_{condition}_clean' / name
                     for name in ('results.json', 'metrics.csv', 'best.pt'))
    files.extend([ROOT / 'outputs/ocr_b3c_common_comparison/verification.json',
                  ROOT / 'outputs/ocr_b3c_common_comparison/predictions.csv',
                  ROOT / 'data/manifests/ocr/b3c_common/protocol.json',
                  ROOT / 'data/manifests/gan_b3c/protocol.json',
                  ROOT / 'outputs/gan_b3_c_comparison/gan_diagnostics.json',
                  ROOT / 'outputs/gan_b3_c_comparison/full_state_verification.json'])
    files.extend([ROOT / 'outputs/ocr_b3c_common_comparison/progress_summary.csv',
                  ROOT / 'outputs/ocr_b3c_common_comparison/progress_interpretation.json'])
    manifest = {'date': '2026-11-29', 'characters': len(text), 'whitespace_words': len(text.split()),
                'tables': tables, 'figure_count': sum(len(v) for v in additions.values()),
                'files': {p.relative_to(ROOT).as_posix(): hashlib.sha256(p.read_bytes()).hexdigest() for p in files}}
    (OUTPUT / 'evidence_manifest.json').write_text(json.dumps(manifest, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({k:v for k,v in manifest.items() if k!='files'}, ensure_ascii=True))
    print(path)


if __name__ == '__main__':
    render()
