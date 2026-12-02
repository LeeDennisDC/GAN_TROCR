"""Create an editable 10-minute PPTX, five-page study PDF and defense Q&A.

All research values come from preserved local experiment outputs. This never
edits the thesis HWP, trains models, or reruns OCR. Slide PDF and PPTX share
one scene description; the PDF is a layout reference, not an Office rendering.
"""

import csv
import hashlib
import json
import math
import re
from pathlib import Path
from xml.sax.saxutils import escape

import pymupdf
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.util import Inches, Pt
from pptx.oxml.xmlchemy import OxmlElement
from reportlab.pdfgen import canvas
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib import colors
from reportlab.lib.styles import ParagraphStyle
from reportlab.lib.enums import TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, PageBreak, KeepTogether
from docx import Document
from docx.shared import Pt as WordPt, Cm
from docx.oxml import OxmlElement as WordElement
from docx.oxml.ns import qn

from src.defense_content import TITLE, SUBTITLE, TALKS, SUMMARY, QUESTIONS, SOURCES, REFERENCES

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "docs/발표자료"
BUILD = ROOT / "outputs/defense_materials"
FONT = Path("C:/Windows/Fonts/malgun.ttf")
BOLD = Path("C:/Windows/Fonts/malgunbd.ttf")
W, H = 13.333333, 7.5
NAVY, TEAL, AMBER, GRAY, PALE, WHITE = "14253D", "138A86", "D18A35", "5C6B7A", "F1F5F9", "FFFFFF"


def sha(path):
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read_csv(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def safe_text(text):
    # The installed Korean font lacks these mathematical glyphs. Use an
    # explicit ASCII spelling rather than silently losing a minus/exponent.
    return text.replace("10⁻⁶", "10^-6").replace("x̂", "x_hat").replace("−", "-")


def wrap(text, size, width, bold=False):
    font = ImageFont.truetype(str(BOLD if bold else FONT), round(size * 3))
    result = []
    for paragraph in text.split("\n"):
        current = ""
        for char in paragraph:
            if current and font.getlength(current + char) / 3 > width * 72:
                result.append(current.rstrip());current = char.lstrip()
            else:
                current += char
        result.append(current)
    return result


class Scene:
    def __init__(self, title, index, seconds=None, section="", source="", dark=False, main_count=12):
        self.title, self.index, self.seconds = title, index, seconds
        self.items = []
        self.dark = dark
        self.rect(0, 0, W, H, NAVY if dark else WHITE)
        if index != 1:
            self.text(.55, .30, 11.9, .25, section, 11, TEAL if not dark else "80D1CB", True)
            self.text(.55, .76, 12.1, .70, title, 27, WHITE if dark else NAVY, True)
            self.line(.55, 1.47, 12.75, 1.47, "DCE5ED" if not dark else "496076", .8)
        self.text(.55, 7.10, 11.6, .20, source or "이동채  |  GAN 기반 필체 증강 · KR-TROCR", 8.5,
                  "A8BACB" if dark else GRAY)
        number = f"{index:02d} / {main_count}" if index <= main_count else f"부록 A{index-main_count}"
        self.text(11.9, 7.08, .90, .22, number, 9, WHITE if dark else GRAY)

    def rect(self, x, y, w, h, fill=PALE, border=None, rounded=False):
        self.items.append(("rect", x, y, w, h, fill, border, rounded))

    def text(self, x, y, w, h, text, size=18, color=NAVY, bold=False, align="left", leading=1.20):
        text = safe_text(text)
        lines = wrap(text, size, w, bold)
        needed = len(lines) * size * leading / 72
        if needed > h + .035:
            raise ValueError(f"Slide {self.index}: textbox too short ({needed:.2f}>{h}): {text[:70]}")
        self.items.append(("text", x, y, w, h, lines, size, color, bold, align, leading))

    def line(self, x1, y1, x2, y2, color=TEAL, width=1.5):
        self.items.append(("line", x1, y1, x2, y2, color, width))

    def arrow(self, x, y, w=.45, h=.25, direction="right"):
        self.items.append(("arrow", x, y, w, h, direction))

    def image(self, path, x, y, w, h):
        self.items.append(("image", x, y, w, h, str(path)))

    def card(self, x, y, w, h, label, body, accent=TEAL, size=17):
        self.rect(x, y, w, h, PALE, rounded=True)
        self.rect(x, y, .055, h, accent)
        self.text(x+.20, y+.16, w-.4, .46, label, 20, accent, True)
        self.text(x+.20, y+.79, w-.4, h-.90, body, size)


def table(scene, x, y, widths, rows, row_height=.55, sizes=16, highlight=None):
    xx = x
    for ri, row in enumerate(rows):
        xx = x
        for ci, (width, value) in enumerate(zip(widths, row)):
            fill = NAVY if ri == 0 else "E7F4F1" if highlight == ri else PALE if ri % 2 else WHITE
            scene.rect(xx, y + ri * row_height, width-.025, row_height-.025, fill)
            scene.text(xx+.10, y + ri * row_height+.11, width-.20, row_height-.14,
                       str(value), sizes, WHITE if ri == 0 else NAVY, ri == 0 or highlight == ri)
            xx += width


def bars(scene, x, y, w, labels, values, maximum, unit="%", highlight=-1, decimals=2):
    for i, (label, value) in enumerate(zip(labels, values)):
        yy = y + i * .68
        scene.text(x, yy+.06, 1.65, .34, label, 16)
        bw = (w-3.45) * value / maximum
        scene.rect(x+1.8, yy, w-3.45, .42, "E6EDF3")
        scene.rect(x+1.8, yy, bw, .42, TEAL if i == highlight else "7E93A9")
        scene.text(x+w-1.45, yy+.04, 1.45, .37, f"{value:.{decimals}f}{unit}", 17,
                   TEAL if i == highlight else NAVY, True)


def build_scenes():
    initial = {r["model"]: r for r in read_csv(ROOT / SOURCES["초기 OCR"])}
    final = read_csv(ROOT / SOURCES["최종 OCR"])
    diagnostics = json.loads((ROOT / SOURCES["GAN 진단"]).read_text(encoding="utf-8"))["runs"]
    protocol = json.loads((ROOT / SOURCES["선별·수량"]).read_text(encoding="utf-8"))
    counts = [protocol["review_counts"][k]["사용"] for k in ("control", "b2", "b3c")]
    scenes = []
    def new(i, title, section, source="", dark=False):
        s = Scene(title, i, TALKS[i-1][1] if i <= 12 else None, section, source, dark)
        scenes.append(s);return s
    s = new(1, "연구 소개", "", dark=True)
    s.text(.75, .65, 11.9, .4, "학위논문 발표 · 10분", 16, "80D1CB", True)
    s.text(.75, 1.65, 11.8, 1.6, TITLE, 32, WHITE, True)
    s.text(.80, 3.55, 11.6, .5, SUBTITLE, 21, "CBDAE6")
    s.rect(.80, 4.60, 11.7, .88, "203A52", rounded=True)
    s.text(1.04, 4.82, 11.1, .45, "기존 GAN의 원리  →  목적함수 개량  →  OCR에서 얻은 효과", 20, WHITE)
    s.text(.80, 6.12, 11.7, .40, "이동채  |  충북대학교 산업인공지능학과", 18, WHITE)

    s = new(2, "같은 글자를 유지하면서, 더 다른 필체를 만들 수 있는가?", "01  RESEARCH QUESTION")
    for x, title, text in [(.65,"자료 부족","손글씨는 획·기울기·자모 배치가 다양합니다."),
                           (4.82,"생성만으로는 부족","표본 수 증가와 유효 정보 증가는 다릅니다."),
                           (8.99,"연구 목표","다양성 + 문자 보존을 OCR 학습으로 연결합니다.")]:
        s.card(x, 2.05, 3.65, 2.58, title, text)
    s.text(.85, 5.25, 11.6, .92, "글자 원본 → GAN 생성·선별 → 원본과 함께 OCR 학습 → 문헌 인식·TXT", 22, NAVY, True)
    s.text(.85, 6.30, 11.5, .36, "LLM 보정 없이, 순수 OCR의 문자 오류율(CER)로 평가", 16, GRAY)

    s = new(3, "기준 모델: 문자 조건부 WGAN-GP", "02  EXISTING GAN", "선행 연구: WGAN-GP [R1] · 실제 구현: 문자 조건부 생성기 / projection critic")
    s.card(.70, 2.45, 2.10, 1.65, "입력", "라벨 y + 잡음 z", size=16)
    s.arrow(2.95, 3.12)
    s.card(3.55, 2.45, 2.10, 1.65, "생성기 G", "글자 이미지 생성", size=16)
    s.arrow(5.80, 3.12)
    s.card(6.40, 2.45, 2.10, 1.65, "생성 이미지", "x = G(z, y)", size=16)
    s.arrow(8.65, 3.12)
    s.card(9.25, 2.45, 3.05, 1.65, "critic D", "실제·생성 분포를 점수화", size=16)
    s.text(9.3, 1.75, 3.0, .38, "실제 글자 이미지도 입력", 16, GRAY)
    s.arrow(10.4, 2.15, .25, .25, "down")
    s.rect(1.0, 4.8, 11.1, 1.20, PALE, rounded=True)
    s.text(1.25, 5.03, 10.6, .70, "G는 평가를 개선하도록 갱신됩니다.\nD의 점수는 ‘진짜일 확률’이나 OCR 정확도가 아닙니다.", 20)

    s = new(4, "개량의 두 축: 출력 변화와 문자 정체성", "03  WHY MODIFY THE OBJECTIVE?", "표본: 최종 대조 GAN의 ‘가’·같은 라벨에서 sample 1~4 (선별 전, 정성 예시)")
    s.card(.70, 1.9, 5.77, 2.35, "다양성", "같은 라벨에서 z를 바꿔도 비슷한 모양만 반복될 수 있습니다.\n→ B2: 출력 변화량을 학습 목적에 반영", size=17)
    s.card(6.72, 1.9, 5.77, 2.35, "문자 보존", "차이만 크게 만들면 획·배경이 변하거나 다른 글자처럼 될 수 있습니다.\n→ B3-C: 목표 문자의 분류 신호 추가", accent=AMBER, size=17)
    s.text(.85, 4.72, 4.4, .40, "같은 글자 y = ‘가’, 서로 다른 z", 18, NAVY, True)
    paths = sorted((ROOT / "data/generated/b3c_control_clean/가").glob("*.png"))[:4]
    for i, path in enumerate(paths):
        s.image(path, 5.7+i*1.05, 4.62, .78, .78)
    s.text(.85, 5.88, 11.6, .68, "이미지가 달라 보이는 것만으로 효과를 판정하지 않고,\n문자 보존·선별 결과·최종 CER을 각각 확인합니다.", 19)

    s = new(5, "B2: 다양성의 비교 방식과 적용 강도를 제어", "04  MODIFICATION 1", "mode-seeking 발상 [R2]을 현재 한글 생성 문제에 구성 · 수식·일정 상세는 부록 A1")
    s.rect(.75, 1.83, 11.8, .65, "E6F3F1", rounded=True)
    s.text(1.0, 1.97, 11.3, .4, "r = 생성 이미지의 차이 / 잠재 벡터의 차이", 23, TEAL, True)
    for x,y,title,text in [(.75,2.85,"① 같은 문자·두 잠재 벡터","x1=G(z1,y), x2=G(z2,y)"),
                           (6.85,2.85,"② 두 공간 해상도","2배·4배 평균 풀링 후 거리 평균"),
                           (.75,4.05,"③ 보상 상한 0.1","과도한 픽셀 차이 추구를 제한"),
                           (6.85,4.05,"④ 지연 후 점진 증가","먼저 기본 형태를 학습한 뒤 적용")]:
        s.rect(x,y,5.70,1.0,PALE,rounded=True)
        s.text(x+.16,y+.10,5.38,.34,title,18,TEAL,True)
        s.text(x+.16,y+.56,5.38,.31,text,15)
    s.line(1.0,6.18,4.0,6.18,GRAY,2)
    s.line(4.0,6.18,7.0,5.55,TEAL,3)
    s.line(7.0,5.55,12.05,5.55,TEAL,3)
    for x,label in [(1.0,"0"),(3.73,"150"),(6.73,"300"),(11.65,"600 epoch")]:
        s.text(x,6.34,1.4,.27,label,12,GRAY)
    s.text(1.0,5.70,2.4,.3,"가중치 0",14,GRAY)
    s.text(8.0,5.87,3.2,.34,"최대 w_div = 0.01",15,TEAL,True)

    s = new(6, "B3-C: ‘목표 글자 유지’를 직접 학습", "05  MODIFICATION 2", "Q2는 고정; G까지의 미분 경로는 유지 · B2 hard 다양성 항을 함께 사용")
    for x,w,title,text in [(.70,2.00,"생성기 G","같은 y, 다른 z"),(3.35,2.55,"두 이미지","x1 / x2"),(6.55,2.55,"고정 분류기 Q2","185개 라벨 분류"),(9.75,2.85,"문자 오차","목표 y와 CE 계산")]:
        s.card(x,2.05,w,1.65,title,text,size=16)
    for x in [2.80,6.0,9.2]:s.arrow(x,2.75,.35,.23)
    s.rect(.8,4.15,11.7,.82,"E6F3F1",rounded=True)
    s.text(1.0,4.34,11.3,.46,"L_G = L_adv + w_div × L_div + w_char × L_char",22,TEAL,True)
    s.text(.90,5.35,11.55,.95,"채점기는 고정하고, 생성기가 오차를 수정하도록 학습합니다.\nw_char: 150 epoch까지 0 → 300 epoch에 1.0 → 이후 유지",20)

    s = new(7, "같은 자료·같은 일정에서 비교", "06  CONTROLLED PROTOCOL", "단일 seed 4060 · 2개 개발 페이지의 수동 줄 영역 39개 · 전체 페이지 자동 탐지 평가는 아님")
    for x,title,metric,desc in [(.75,"GAN 입력","2,448장 / 185자","원본만 사용\n세 조건 각각 600 epoch"),
                                (4.9,"OCR 학습","각 4,072개","원본 2,448 + 생성 1,522\n+ 실제 문헌 102줄"),
                                (9.05,"학습 비중","문헌 25%","누적 16개 중\n문헌 4 + 글자 12")]:
        s.rect(x,2.0,3.53,3.05,PALE,rounded=True)
        s.text(x+.18,2.18,3.17,.4,title,20,TEAL,True)
        s.text(x+.18,2.95,3.17,.5,metric,23,NAVY,True)
        s.text(x+.18,3.9,3.17,.80,desc,16)
    s.text(.9,5.65,11.7,.75,"생성 수량은 글자별 최솟값으로 일치시킵니다.\nGAN 초기값·표본 순서 공통, 최초 150 epoch 로그 동일",20)

    s = new(8, "초기 GAN 증강으로 OCR 오류 감소", "07  EFFECT: AUGMENTED TRAINING", "초기 동일 39개 줄 평가 · 공백 제외 CER · 원본 학습 대비 증강 효과와 GAN 변형 간 비교를 구분")
    vals = [float(initial[k]["no_space_CER"])*100 for k in ("ocr_d0","ocr_control","ocr_b2")]
    bars(s,.80,2.15,7.9,["원본만 학습","대조 GAN 추가","B2 GAN 추가"],vals,100,highlight=2,decimals=4)
    s.rect(9.05,2.10,3.4,2.3,"E6F3F1",rounded=True)
    s.text(9.27,2.37,2.96,.42,"원본 → B2 증강",17,TEAL,True)
    s.text(9.27,3.08,2.96,.65,"−2.2659%p",29,TEAL,True)
    s.text(.95,5.0,11.4,.55,"공백 포함 CER도 77.1804% → 75.8662%",23,NAVY,True)
    s.text(.95,5.95,11.5,.52,"핵심: 생성 자료를 원본과 결합한 학습의 효용을 관찰했습니다.",19)

    s = new(9, "문자 보존 손실과 자동 사용 후보의 변화", "08  EFFECT: GENERATION", "최종 epoch 학습 진단 / 조건당 4,625장 생성 · 자동 후보는 사람 정답이나 독립 정확도가 아님")
    s.text(.8,1.92,5.4,.4,"고정 Q2 문자 CE",21,TEAL,True)
    s.text(6.85,1.92,5.55,.4,"동일 OCR 기준의 자동 사용 후보",21,TEAL,True)
    bars(s,.8,2.70,5.6,["대조군","B2","B3-C"],[r["final_training_character_ce"] for r in diagnostics],1,unit="",highlight=2,decimals=3)
    bars(s,6.85,2.70,5.6,["대조군","B2","B3-C"],counts,2500,unit="장",highlight=2,decimals=0)
    s.text(.95,5.2,11.4,.50,"B3-C 사용 후보: 대조군 대비 +383장",22,NAVY,True)
    s.text(.95,6.0,11.4,.56,"선별 전 픽셀 MAE 0.1857 → 0.1828: 문자 보존과 변화량은 따로 확인",17,GRAY)

    s = new(10, "초기 모델에서 최종 시스템까지", "09  EFFECT: INTEGRATED PIPELINE", "같은 정답 662자 기준 · 학습·GAN 증강·문헌 비중·원본 정정이 결합된 단계별 관찰")
    stages=read_csv(ROOT/SOURCES["단계별 변화"])
    labels=["사전학습","원본 학습","초기 B2 증강","문헌 25% B2","최종 B3-C"]
    for i,(row,label) in enumerate(zip(stages,labels)):
        x=1.05+i*2.36;v=float(row["no_space_CER"])*100;yy=4.6-(v-65)/25*2.4
        if i:
            prev=float(stages[i-1]["no_space_CER"])*100;py=4.6-(prev-65)/25*2.4
            s.line(x-2.36+.30,py+.16,x+.30,yy+.16,TEAL,2.5)
        s.rect(x+.16,yy,.28,.28,TEAL,rounded=True)
        s.text(x-.10,yy-.56,1.8,.42,f"{v:.4f}%",19,TEAL,True)
        s.text(x-.35,4.98,2.05,.55,label,16,NAVY,True,align="center")
    s.rect(.95,5.92,11.6,.65,"E6F3F1",rounded=True)
    s.text(1.15,6.08,11.2,.39,"−15.2568%p  |  상대 오류 −17.50%  |  편집 오류 577 → 476개",21,TEAL,True)

    s = new(11, "최종 자료를 맞춘 직접 비교도 함께 제시", "10  MATCHED COMPARISON", "같은 개발 39개 영역 · 공백 포함 N=837 / 제외 N=662 · 실제 업데이트는 AMP 생략으로 차이")
    rows=[["조건","공백 포함 CER","공백 제외 CER","실제 업데이트"]]
    for name,row,updates in zip(["대조군","B2","B3-C"],final,[998,998,997]):
        rows.append([name,f"{float(row['strict_CER'])*100:.4f}%",f"{float(row['no_space_CER'])*100:.4f}%",f"{updates}회"])
    table(s,.8,2.10,[2.3,3.2,3.2,2.8],rows,.65,18,highlight=3)
    s.text(.95,5.12,11.4,.85,"B3-C는 대조군과 공백 포함 동률, 공백 제외 오류 1개 감소\n전체 시스템의 성과와 개별 손실의 추가 기여는 구분합니다.",20)
    s.text(.95,6.30,11.4,.34,"다음 검증: 현재 설정 고정 → 복수 seed → 독립 문헌·작성자",17,TEAL,True)

    s = new(12, "생성 목적을 개량하고, 실제 OCR까지 연결했습니다", "11  TAKEAWAYS", dark=True)
    for y,num,title,body in [(1.95,"01","개량 방식","다양성의 일정·상한 제어 + 고정 분류기의 문자 보존"),
                             (3.35,"02","초기 증강 성과","원본 대비 공백 제외 CER −2.2659%p"),
                             (4.75,"03","전체 처리 절차의 성과","초기 모델 대비 −15.2568%p / 상대 오류 −17.50%")]:
        s.text(.85,y,1.1,.62,num,30,"80D1CB",True)
        s.text(2.0,y,10.4,.43,title,22,WHITE,True)
        s.text(2.0,y+.58,10.4,.46,body,19,"CBDAE6")
    s.text(2.0,6.35,10.5,.36,"독립 문헌·실제 필체·대량 문자로 적용 범위를 확장",17,"80D1CB")

    s = new(13, "A1. 목적함수와 업데이트 경로", "Q&A ONLY · 본발표에서 숨김", "선행: Gulrajani et al. (2017) · Mao et al. (2019) · 구현 수식은 현재 코드 기준")
    for y,title,formula in [(1.85,"critic","L_D = mean D(fake,y) − mean D(real,y) + 10 × GP"),
                            (2.95,"다양성","r = 평균{MAE(P2), MAE(P4)} / max(MAE(z1,z2), 10⁻⁶)\nL_div = −mean(min(r, 0.1))"),
                            (4.40,"문자 보존","L_char = [CE(Q(x1),y) + CE(Q(x2),y)] / 2"),
                            (5.50,"생성기","L_G = −mean D(x1,y) + w_div L_div + w_char L_char")]:
        s.text(.85,y,2.0,.35,title,17,TEAL,True)
        s.text(2.95,y,9.5,.90 if y==2.95 else .52,formula,18)
    s.text(.85,6.50,11.6,.27,"GP = E[(||∇ D(x̂,y)||₂ − 1)²] · Q2는 고정, 두 생성 결과의 미분은 G로 전달",13,GRAY)

    s = new(14, "A2. 데이터 수와 평가 범위", "Q&A ONLY · 본발표에서 숨김", "자료 출처·같은 작성자·개발 평가라는 범위를 구분합니다.")
    table(s,.75,1.9,[3.1,2.1,6.45],[["구분","수량","설명"],["초기 글자 원본","2,475장","폰트·합성 포함 / 실제 작성자 수와 다름"],
          ["정정 글자 원본","2,448장","미지원 폰트 렌더링 27장 공통 제외"],["실제 문헌","102줄","승인 145줄 중 토큰 미지원 한자 포함 43줄 제외"],
          ["OCR 조건별 목록","4,072개","2,448 + 생성 1,522 + 문헌 102"],["평가","39개 줄","두 개발 페이지 수동 ROI / 새 작성자 독립 시험 아님"]],.65,15)
    s.text(.9,6.15,11.6,.56,"185개 받침 없는 현대 음절 · 옛한글 전체 아님 · 자동 검출·PaddleOCR/EasyOCR 새 비교는 별도",16)

    s = new(15, "A3. 고정 Q2는 무엇을 검증했는가", "Q&A ONLY · 본발표에서 숨김", "분류기 검증 macro는 문헌 OCR 정확도가 아니며, 생성 품질의 독립 정답 기준도 아닙니다.")
    table(s,.8,1.95,[3.9,3.8,3.8],[["동일 정정 자료 비교","Q1","Q2"],["학습 / 검증","1,747 / 356장","1,747 / 356장"],
          ["검증 macro","70.0000%","92.1622%"],["선택 epoch","36 / 총 50","46 / 총 50"],["차이","변형 없음","학습 시 제한적 회전·이동·크기 변형"]],.62,16)
    s.text(.95,5.45,11.3,1.0,"95%는 당시 운영 기준이었으며 예비 연결의 이론적 경계가 아닙니다.\n독립 확인용 부재와 Q2의 혼동은 한계로 유지하고, GAN→OCR 비교를 실제로 수행했습니다.",19)

    s = new(16, "A4. 오류 분해와 답변의 범위", "Q&A ONLY · 본발표에서 숨김", "공백 제외 오류 합계: 대조군 477 / B2 481 / B3-C 476 · 지표별 전체 비교를 함께 보고")
    table(s,.8,1.85,[2.6,2.4,2.4,2.4,1.7],[["조건","치환 S","삭제 D","삽입 I","합계"],
          ["대조군",405,34,38,477],["B2",410,32,39,481],["B3-C",416,31,29,476]],.58,17,highlight=3)
    s.text(.9,4.55,11.5,.65,"CER=(S+D+I)/N · %p는 절대 차이, 상대 감소율은 초기 값으로 나눈 비율",17,TEAL,True)
    for i,(tag,label,url) in enumerate(REFERENCES):
        s.text(.9,5.45+i*.37,11.5,.28,f"[R{i+1}] {label}",11,GRAY)
    assert len(scenes)==16 and sum(t[1] for t in TALKS)==540
    return scenes


def color(value):
    return RGBColor.from_string(value)


def render_deck(scenes, talks=None, pptx_name="GAN_OCR_10분_발표.pptx",
                pdf_name="GAN_OCR_발표_확인용.pdf", script_name="발표대본_10분.txt", reserve=60):
    talks = TALKS if talks is None else talks
    main_count = len(talks)
    total_seconds = sum(t[1] for t in talks)
    prs = Presentation();prs.slide_width=Inches(W);prs.slide_height=Inches(H)
    prs.core_properties.title = TITLE.replace("\n", " ")
    prs.core_properties.author = "이동채"
    pdfpath=OUT/pdf_name
    c=canvas.Canvas(str(pdfpath),pagesize=(W*72,H*72))
    c.setTitle(f"GAN 기반 필체 증강 · {(total_seconds+reserve)//60}분 발표 확인용")
    speaker=[]
    for scene in scenes:
        slide=prs.slides.add_slide(prs.slide_layouts[6])
        if scene.index>main_count: slide._element.set("show","0")
        for item in scene.items:
            kind,*v=item
            if kind=="rect":
                x,y,w,h,fill,border,rounded=v
                shape=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, Inches(x),Inches(y),Inches(w),Inches(h))
                shape.fill.solid();shape.fill.fore_color.rgb=color(fill)
                if border:shape.line.color.rgb=color(border)
                else:shape.line.fill.background()
                if rounded:
                    shape.adjustments[0]=.12
                c.setFillColor(colors.HexColor('#'+fill));c.setStrokeColor(colors.HexColor('#'+(border or fill)))
                c.roundRect(x*72,(H-y-h)*72,w*72,h*72,7 if rounded else 0,fill=1,stroke=int(border is not None))
            elif kind=="text":
                x,y,w,h,lines,size,hexcolor,bold,align,leading=v
                box=slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
                frame=box.text_frame;frame.clear();frame.word_wrap=False
                frame.margin_left=frame.margin_right=frame.margin_top=frame.margin_bottom=0
                from pptx.enum.text import PP_ALIGN
                for index,line in enumerate(lines):
                    p=frame.paragraphs[0] if index==0 else frame.add_paragraph()
                    p.text=line;p.space_after=Pt(0);p.space_before=Pt(0);p.line_spacing=Pt(size*leading)
                    p.alignment=PP_ALIGN.CENTER if align=="center" else PP_ALIGN.LEFT
                    for run in p.runs:
                        run.font.name="Malgun Gothic";run.font.size=Pt(size);run.font.bold=bold;run.font.color.rgb=color(hexcolor)
                        props=run._r.get_or_add_rPr();ea=OxmlElement('a:ea');ea.set('typeface','맑은 고딕');props.append(ea)
                c.setFont("MGB" if bold else "MG",size);c.setFillColor(colors.HexColor('#'+hexcolor))
                for index,line in enumerate(lines):
                    yy=(H-y)*72-size*.96-index*size*leading
                    if align=="center":c.drawCentredString((x+w/2)*72,yy,line)
                    else:c.drawString(x*72,yy,line)
            elif kind=="line":
                x1,y1,x2,y2,hexcolor,width=v
                shape=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1),Inches(y1),Inches(x2),Inches(y2))
                shape.line.color.rgb=color(hexcolor);shape.line.width=Pt(width)
                c.setStrokeColor(colors.HexColor('#'+hexcolor));c.setLineWidth(width);c.line(x1*72,(H-y1)*72,x2*72,(H-y2)*72)
            elif kind=="arrow":
                x,y,w,h,direction=v
                shape=slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW if direction=="down" else MSO_SHAPE.RIGHT_ARROW,Inches(x),Inches(y),Inches(w),Inches(h))
                shape.fill.solid();shape.fill.fore_color.rgb=color(TEAL);shape.line.fill.background()
                c.setFillColor(colors.HexColor('#'+TEAL))
                path=c.beginPath()
                points=([(0,.25),(.6,.25),(.6,0),(1,.5),(.6,1),(.6,.75),(0,.75)] if direction=="right" else
                        [(.25,0),(.75,0),(.75,.6),(1,.6),(.5,1),(0,.6),(.25,.6)])
                for i,(xx,yy) in enumerate(points):
                    if i==0:path.moveTo((x+xx*w)*72,(H-y-yy*h)*72)
                    else:path.lineTo((x+xx*w)*72,(H-y-yy*h)*72)
                path.close();c.drawPath(path,fill=1,stroke=0)
            elif kind=="image":
                x,y,w,h,path=v
                slide.shapes.add_picture(path,Inches(x),Inches(y),Inches(w),Inches(h))
                c.drawImage(path,x*72,(H-y-h)*72,w*72,h*72,mask='auto')
        if scene.index<=main_count:
            title,seconds,script=talks[scene.index-1]
            notes=f"{scene.index:02d}. {title}\n목표 {seconds}초 / 본발표 합계 {total_seconds//60}분 + 여유 {reserve}초\n\n발표 대본\n{script}"
            speaker.append(notes)
        else:
            notes=f"질의응답용 부록 A{scene.index-main_count}. 본발표에서는 숨김 처리했습니다.\n관련 질문에만 열어 설명합니다."
        notes+='\n\n실험 근거\n'+'\n'.join(f'{k}: {v}' for k,v in SOURCES.items())
        if scene.index in (3,5,13,16):notes+='\n\n선행 연구\n'+'\n'.join(f'{name}: {label}\n{url}' for name,label,url in REFERENCES)
        slide.notes_slide.notes_text_frame.text=notes
        c.showPage()
    c.save();prs.save(OUT/pptx_name)
    (OUT/script_name).write_text(f"본발표 {main_count}장 / 목표 {total_seconds}초({total_seconds//60}분), 전환·여유 {reserve}초\n부록 4장은 본발표 숨김\n\n"+"\n\n".join(speaker),encoding="utf-8")


def paragraph_styles():
    return {
        "h1":ParagraphStyle('h1',fontName='MGB',fontSize=17,leading=23,textColor=colors.HexColor('#'+NAVY),spaceAfter=15,wordWrap='CJK'),
        "h2":ParagraphStyle('h2',fontName='MGB',fontSize=11.4,leading=17,textColor=colors.HexColor('#'+TEAL),spaceBefore=8,spaceAfter=4,wordWrap='CJK',keepWithNext=True),
        "body":ParagraphStyle('body',fontName='MG',fontSize=10.3,leading=15.5,textColor=colors.HexColor('#'+NAVY),spaceAfter=7,wordWrap='CJK'),
        "small":ParagraphStyle('small',fontName='MG',fontSize=8.4,leading=12,textColor=colors.HexColor('#'+GRAY),spaceAfter=5,wordWrap='CJK'),
    }


def p(text, style):
    return Paragraph(escape(safe_text(text)).replace('\n','<br/>'),style)


def footer(canvas, doc):
    canvas.setFont('MG',8);canvas.setFillColor(colors.HexColor('#'+GRAY))
    canvas.drawString(43,24,'이동채 · GAN–OCR 논문 발표 준비 · 2026-11-29')
    canvas.drawRightString(A4[0]-43,24,str(doc.page))


def write_study():
    styles=paragraph_styles();flow=[]
    for index,(title,sections) in enumerate(SUMMARY):
        if index:flow.append(PageBreak())
        flow.append(p(title,styles['h1']))
        for heading,text in sections:
            flow.extend([p(heading,styles['h2']),p(text,styles['body'])])
        flow.append(p('근거: 저장소의 초기/문헌25%/최종 OCR 결과, GAN 프로토콜, 선별 목록 및 학습 코드. 질문지는 별도 파일로 제공.',styles['small']))
    SimpleDocTemplate(str(OUT/'연구이해_5페이지_요약.pdf'),pagesize=A4,leftMargin=43,rightMargin=43,topMargin=40,bottomMargin=40).build(flow,onFirstPage=footer,onLaterPages=footer)
    with pymupdf.open(OUT/'연구이해_5페이지_요약.pdf') as doc:
        if len(doc)!=5:raise ValueError('Study guide must be exactly 5 pages; got '+str(len(doc)))


def write_questions(questions=None, filename_suffix=""):
    questions = QUESTIONS if questions is None else questions
    styles=paragraph_styles();flow=[p('논문 발표 · 디펜스 예상 질문과 답변',styles['h1'])]
    flow.append(p('연습 방법: 먼저 질문만 보고 20~30초로 답한 뒤 모범 답변과 비교하세요. 긴 답은 첫 문장부터 말하고 질문자가 요청할 때 근거를 추가합니다. 측정하지 않은 결과는 추정해서 답하지 않습니다.',styles['body']))
    flow.append(p('가장 먼저 준비할 질문',styles['h2']))
    for number in [1,2,9,14,15,22,26,28,29,33,34,36]:
        flow.append(p(f'{number:02d}. {questions[number-1][1]}',styles['body']))
    flow.append(PageBreak())
    category=None
    for number,(group,question,answer,slide) in enumerate(questions,1):
        if group!=category:
            flow.append(p(group,styles['h1'] if number==1 else styles['h2']));category=group
        flow.append(p(f'Q{number:02d}. {question}',styles['h2']))
        flow.append(p(answer,styles['body']))
        flow.append(p('찾아볼 슬라이드: '+slide,styles['small']))
    flow.append(PageBreak());flow.append(p('핵심 수치와 답변 원칙',styles['h1']))
    for text in [
        '초기 증강: 공백 제외 CER 85.4985% → 83.2326%, −2.2659%p.',
        '전체 시스템: 87.1601% → 71.9033%, −15.2568%p / 상대 오류 −17.5043%.',
        '같은 최종 자료: 공백 포함 대조군/B2/B3-C = 64.8746/64.5161/64.8746%; 공백 제외 = 72.0544/72.6586/71.9033%.',
        '최종 실제 업데이트: 998 / 998 / 997회. 비교 단위: 39개 수동 줄 영역, 두 개발 페이지.',
        '원본 2,448 + 생성 1,522 + 문헌 102 = 각 4,072개. 185개 원본 라벨 / 163개 생성 선택 라벨.',
        '피할 표현: 모든 OCR에서 향상 / 한글 전체 해결 / 전체 페이지 자동 탐지 검증 / 통계적 유의성 확인 / 15.26%p가 GAN 손실 하나의 효과 / CER을 인식률로 변경.',
    ]:flow.append(p(text,styles['body']))
    for label,path in SOURCES.items():flow.append(p(label+' — '+path,styles['small']))
    for label,text,url in REFERENCES:flow.append(p(label+' — '+text+' '+url,styles['small']))
    SimpleDocTemplate(str(OUT/f'디펜스_예상질문_답변{filename_suffix}.pdf'),pagesize=A4,leftMargin=43,rightMargin=43,topMargin=42,bottomMargin=40).build(flow,onFirstPage=footer,onLaterPages=footer)
    doc=Document();section=doc.sections[0]
    section.top_margin=section.bottom_margin=Cm(2);section.left_margin=section.right_margin=Cm(2)
    style=doc.styles['Normal'];style.font.name='맑은 고딕';style.font.size=WordPt(10.5)
    style.element.rPr.rFonts.set(qn('w:eastAsia'),'맑은 고딕')
    style.paragraph_format.space_after=WordPt(6);style.paragraph_format.line_spacing=1.2
    doc.add_heading('논문 발표·디펜스 예상 질문과 답변',0)
    doc.add_paragraph('질문 40개 · 각 답변은 현재 완료된 실험 범위를 기준으로 작성했습니다. 자유롭게 메모를 추가해 연습하세요.')
    category=None
    for number,(group,question,answer,slide) in enumerate(questions,1):
        if group!=category:doc.add_heading(group,1);category=group
        doc.add_heading(f'Q{number:02d}. {question}',2)
        doc.add_paragraph(answer);doc.add_paragraph('관련 슬라이드: '+slide)
    doc.save(OUT/f'디펜스_예상질문_답변{filename_suffix}.docx')


def validate(scenes):
    path=OUT/'GAN_OCR_10분_발표.pptx';prs=Presentation(path)
    assert len(prs.slides)==16 and sum(t[1] for t in TALKS)==540
    assert len(QUESTIONS)==40
    for index,slide in enumerate(prs.slides):
        assert bool(slide.notes_slide.notes_text_frame.text.strip())
        assert (slide._element.get('show')=='0')==(index>=12)
        for shape in slide.shapes:
            assert shape.left>=0 and shape.top>=0
            assert shape.left+shape.width<=prs.slide_width+30
            assert shape.top+shape.height<=prs.slide_height+30
    with pymupdf.open(OUT/'GAN_OCR_발표_확인용.pdf') as doc:
        assert len(doc)==16
        previews=BUILD/'slide_previews';previews.mkdir(exist_ok=True)
        tiles=[]
        for i,page in enumerate(doc):
            assert page.get_text().strip()
            pix=page.get_pixmap(matrix=pymupdf.Matrix(.65,.65));pix.save(previews/f'{i+1:02d}.png')
            img=Image.open(previews/f'{i+1:02d}.png').convert('RGB');img.thumbnail((420,240));tiles.append(img.copy())
        grid=Image.new('RGB',(4*430,4*250),'#DDE4EB')
        for i,img in enumerate(tiles):grid.paste(img,((i%4)*430+5,(i//4)*250+5))
        grid.save(BUILD/'slide_contact_sheet.png')
    for name in ['연구이해_5페이지_요약.pdf','디펜스_예상질문_답변.pdf']:
        with pymupdf.open(OUT/name) as doc:
            assert all(page.get_text().strip() for page in doc)
            assert all('\x00' not in page.get_text() for page in doc), 'Missing font glyph in '+name
    with pymupdf.open(OUT/'GAN_OCR_발표_확인용.pdf') as doc:
        assert all('\x00' not in page.get_text() for page in doc), 'Missing mathematical glyph in deck'
        assert '-2.2659%p' in doc[7].get_text()
    with pymupdf.open(OUT/'디펜스_예상질문_답변.pdf') as doc:
        question_pages=len(doc)
    metrics={
        'main_slides':12,'hidden_backup_slides':4,'main_target_seconds':540,'buffer_seconds':60,
        'study_pages':5,'questions':40,'speaker_notes_included':True,
        'presentation_pdf_kind':'Shared-layout reference; not exported by Microsoft PowerPoint',
        'all_slide_shapes_within_canvas':True,
        'speaking_script_characters':sum(len(t[2]) for t in TALKS),
        'question_booklet_pages':question_pages,
        'thesis_hwp_sha256':sha(ROOT/'docs/학위논문_이동채_작성본.hwp'),
        'build_source_sha256':{name:sha(ROOT/name) for name in ('src/create_defense_materials.py','src/defense_content.py')},
        'source_sha256':{v:sha(ROOT/v) for v in SOURCES.values()},
        'files':{p.name:sha(p) for p in OUT.iterdir() if p.is_file()},
    }
    (BUILD/'verification.json').write_text(json.dumps(metrics,ensure_ascii=False,indent=2),encoding='utf-8')
    (BUILD/'content.json').write_text(json.dumps({'talks':TALKS,'summary':SUMMARY,'questions':QUESTIONS,'sources':SOURCES,'references':REFERENCES},ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps({k:v for k,v in metrics.items() if k not in ('source_sha256','files')},ensure_ascii=False,indent=2))


def write_usage():
    text='''논문 발표 준비 자료 안내

1. GAN_OCR_10분_발표.pptx
본발표 12장, 목표 9분(540초)과 전환·여유 1분입니다.
부록 4장은 질의응답용으로 숨김 처리했습니다. 본발표에서 넘기지 않습니다.
각 슬라이드 메모에 목표 시간·발표 대본·실험 근거가 있습니다.
기존 GAN → B2 다양성 제어 → B3-C 문자 보존 → 생성 및 OCR 효과 순서입니다.

2. 연구이해_5페이지_요약.pdf
정확히 5쪽입니다. 먼저 1쪽으로 흐름을 잡고 2~3쪽의 B2/B3-C를 자기 말로 설명해 보세요.
4쪽은 데이터·실험 설정, 5쪽은 실제 성과와 비교 기준입니다.

3. 디펜스_예상질문_답변.pdf / .docx
질문 40개와 답변, 관련 슬라이드 번호가 있습니다. DOCX는 메모·수정용입니다.
처음에는 Q01·02·09·14·15·22·26·28·29·33·34·36을 우선 연습하세요.
질문만 보고 20~30초로 답한 뒤 답변과 비교하는 방법을 권합니다.

4. 발표대본_10분.txt
PPT 메모의 본발표 대본을 따로 읽을 수 있는 파일입니다.
실제 말하는 속도에 따라 시간이 달라지므로 초시계로 2회 이상 연습하세요.
시간이 부족하면 부록을 넣지 말고 본발표의 예시 설명을 줄입니다.

5. GAN_OCR_발표_확인용.pdf
PPT와 같은 레이아웃 데이터에서 생성한 16쪽 확인용 문서입니다.
PowerPoint에서 직접 내보낸 PDF는 아닙니다. 이 환경에는 PowerPoint가 없어
실제 Office 렌더링 검사는 수행하지 못했습니다. 발표 PC에서 PPT를 한 번 열어 확인하세요.
슬라이드 요소의 경계·글자 줄 수·수식 글리프·숨김 부록·메모는 별도로 검사했습니다.

핵심 수치의 구분
초기 B2 증강: 원본 학습 대비 공백 제외 CER 85.4985% → 83.2326%.
전체 시스템: 초기 사전학습 대비 87.1601% → 71.9033%.
전체 감소에는 미세조정·GAN 증강·문헌 학습·자료 정정이 함께 들어갑니다.
같은 최종 자료에서의 B3-C 대 대조군 비교는 공백 포함 동률, 공백 제외 오류 1개 차이입니다.
CER을 인식률로 바꾸지 않았으며, 기존 논문 HWP·PDF·실험 결과는 수정하지 않았습니다.
'''
    (OUT/'사용안내.txt').write_text(text,encoding='utf-8')


def main():
    OUT.mkdir(exist_ok=True);BUILD.mkdir(exist_ok=True)
    if any(OUT.iterdir()):raise FileExistsError('Preserve existing presentation files before regenerating')
    pdfmetrics.registerFont(TTFont('MG',str(FONT)));pdfmetrics.registerFont(TTFont('MGB',str(BOLD)))
    hwp=ROOT/'docs/학위논문_이동채_작성본.hwp';before=sha(hwp)
    scenes=build_scenes();render_deck(scenes);write_study();write_questions();write_usage();validate(scenes)
    assert sha(hwp)==before,'Thesis HWP changed during generation'
    print('Presentation materials created; thesis HWP unchanged.')


if __name__=='__main__':
    main()
