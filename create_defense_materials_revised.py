"""A technical 15-minute defense and a separate beginner study guide."""

import argparse
import json
import re

import pymupdf
from PIL import Image
from pptx import Presentation
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle
from reportlab.platypus import SimpleDocTemplate, PageBreak, Spacer
from docx import Document
from docx.shared import Pt, Cm
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

from src import create_defense_materials as base
from src.defense_beginner_guide import PAGES as ORIGINAL_PAGES
from src.defense_revision_details import detail_pages, example_rows, error_count, EXTRA_SOURCES
from src.extract_hwp_text import extract

PAGES = [(f'{index:02d}. '+title.split('. ',1)[-1], sections)
         for index,(title,sections) in enumerate(detail_pages()+ORIGINAL_PAGES,1)]

BUILD = base.ROOT / 'outputs/defense_materials_technical'
HWP = base.ROOT / 'docs/2025254003 이동채 _ 메인논문.hwp'
PPTX = 'GAN_OCR_15분_기술발표.pptx'
PDF = 'GAN_OCR_15분_기술발표_확인용.pdf'
SCRIPT = '발표대본_15분_기술발표.txt'
GUIDE = '연구이해_처음부터_쉬운해설'
NAVY, TEAL, GRAY, PALE, WHITE = base.NAVY, base.TEAL, base.GRAY, base.PALE, base.WHITE

ARCH_TALK = '''구조를 조금 더 구체적으로 보겠습니다. 생성기는 128차원 잠재 벡터와 32차원으로 바꾼 글자 라벨을 이어 붙입니다. 작은 특징 지도를 만든 뒤 전치 합성곱을 네 번 거쳐 64 곱하기 64의 회색조 사진으로 키웁니다. critic은 반대로 사진을 작은 특징으로 줄이고, 그 특징과 글자 라벨을 연결해 점수를 냅니다. 아래 식은 생성 사진의 평균 점수에서 실제 사진의 평균 점수를 빼고 기울기 페널티를 더한 critic 손실입니다. 여기서 중요한 점은 최종 세 방식이 이 기본 구조를 공통으로 사용했다는 것입니다. 이번 개량은 생성기 크기를 늘린 효과가 아니라, 같은 구조에 추가한 학습 목적과 일정을 비교하는 방향입니다.'''
SCHEDULE_TALK = '''추가 손실을 언제부터 어느 정도로 적용했는지 보겠습니다. 처음 150 epoch에는 다양성과 문자 보존 가중치를 모두 0으로 두었습니다. 먼저 기본 적대적 학습을 진행한 뒤 추가 요구를 주려는 설계입니다. 그 다음 150 epoch 동안 선형으로 강도를 올립니다. 225 epoch에는 다양성 가중치 0.005, 문자 가중치 0.5이고, 300 epoch부터는 각각 0.01과 1.0을 유지합니다. 다만 문자 항은 B3-C에만 적용합니다. 상한과 점진 적용은 지나친 변화 추구를 조절하려는 장치입니다. 이 수치가 최적임을 보인 것은 아니며, 현재 비교에서 고정한 예비 설정입니다.'''
TEACHER_TALK = '''문자 보존에 사용한 Q2는 줄을 읽는 OCR과 다른 모델입니다. 한 글자 이미지를 185개 라벨 중 하나로 분류합니다. 특징을 가로세로 두 구역씩 남겨 위치 정보를 보존하고, 마지막 분류층으로 연결합니다. 같은 정정 자료에서 Q1의 검증 macro 정확도는 70퍼센트, Q2는 약 92.16퍼센트였습니다. macro는 글자별 정확도를 평균낸 값입니다. Q2의 46 epoch 체크포인트를 고정해 사용했습니다. 다만 마, 쌰, 쎠 같은 실패 글자가 남아 있고 독립 문헌 OCR 성능을 뜻하지도 않습니다. 따라서 분류기 점수만으로 결론을 내리지 않고 실제 생성 자료와 OCR까지 비교했습니다.'''
MODIFICATION_TALK = '''먼저 정확히 어느 부분을 바꿨는지 비교하겠습니다. 기준 생성기는 critic에 대한 적대적 손실만 줄입니다. B2는 같은 라벨의 두 출력과 두 잠재 벡터를 비교하는 다양성 항을 더했습니다. 이미지를 2배와 4배 풀링해 비교하고, 보상에 상한을 두고, 적용 강도를 지연 후 점차 올린다는 세 규칙을 구성했습니다. B3-C는 여기에 고정 문자 분류기의 교차 엔트로피를 추가했습니다. 따라서 기본 합성곱 구조를 교체한 것이 아니라 생성기 손실을 계산하고 가중합하는 부분을 개량한 것입니다. 각 비교의 기본 critic 학습은 유지합니다. 다음 장에서 실제 계산을 보겠습니다.'''
DIVERSITY_TALK = '''B2가 추가한 계산은 다음과 같습니다. 같은 글자 y에서 다른 잠재 벡터로 사진 두 장을 만듭니다. 두 사진을 각각 2배와 4배 평균 풀링하고, 두 크기에서의 픽셀 MAE를 평균냅니다. 이 값을 잠재 벡터의 MAE로 나눠 입력 변화에 대한 출력의 반응을 계산합니다. 이것이 r입니다. r에 0.1 상한을 적용하고 음수로 만들어 최소화하면, 일정 수준까지 차이를 키우는 보상이 됩니다. 단일 해상도에서 차이만 계속 키우던 초기 시도와 달리 비교 해상도와 보상 범위를 제어한 것입니다. 다만 이 계산은 문자 의미를 아는 척도가 아니어서, 다음의 문자 보존 신호와 실제 OCR 평가가 필요합니다.'''
OCR_TALK = '''KR-TROCR은 여기서 단순히 결과를 읽어 주기만 하는 것이 아닙니다. GAN이 만든 사진과 목표 글자를 학습 표본으로 받아 디코더를 미세조정합니다. 먼저 사진을 processor로 바꾸고, 정답을 자모로 정규화한 토큰열로 바꿉니다. 이미지 인코더는 고정하고, 예측 토큰과 정답 토큰의 학습 오차를 역전파해 디코더 가중치를 바꿉니다. 학습률은 0.00002입니다. 서로 다른 모양의 가 사진이 같은 정답으로 연결되도록 더 배우게 하는 것이 의도입니다. 실제 문헌 줄도 함께 사용해 연속된 글씨를 학습합니다. GAN과 OCR을 하나의 신경망으로 동시 학습한 것이 아니라 생성 데이터셋을 매개로 연결했습니다. 실제 개선 여부는 같은 평가 문헌의 오류율로 확인했습니다.'''
EXAMPLE_TALK = '''오류가 줄었다는 것이 실제 출력에서는 어떤 모습인지 보겠습니다. 첫 줄은 원본만 학습한 OCR과 B2 사진을 더한 OCR의 비교입니다. 정답은 보이고 한편 우습게도 보였읍니다입니다. 보이고처럼 정답과 맞아진 부분이 생기면서 공백 제외 편집 오류가 8개에서 4개로 줄었습니다. 둘째 줄은 초기 사전학습 모델과 전체 최종 시스템의 비교입니다. 아침에 일어나니 날씨 매우 푹하였다라는 줄에서 문장 앞부분을 더 잘 읽게 되어 오류가 10개에서 2개로 줄었습니다. 푹을 뜰로 읽는 등 오류는 남았습니다. 이 두 줄은 개선을 보여 주기 위해 선택한 예시이며 전체 판단은 39개 영역을 합산한 CER을 사용합니다. 두 비교의 범위도 서로 다릅니다.'''


def talks():
    old = base.TALKS
    order = [old[0], old[1], old[2], ('공통 네트워크 구조',55,ARCH_TALK),
             ('개량 위치의 변경 전후',65,MODIFICATION_TALK),
             ('B2 다양성 계산의 변경',65,DIVERSITY_TALK),
             ('추가 손실의 적용 일정',40,SCHEDULE_TALK),
             old[5], ('생성 사진으로 OCR을 학습하는 방법',65,OCR_TALK),
             old[6], old[7], old[8], old[9], old[10],
             ('실제 인식 결과의 변화',65,EXAMPLE_TALK),old[11]]
    seconds = [20,35,45,45,65,65,40,70,65,60,50,50,55,60,65,50]
    # Read rounded values aloud while preserving precise values on the slides.
    spoken = {'85.4985':'85.50', '83.2326':'83.23', '2.2659':'2.27',
              '77.1804':'77.18', '75.8662':'75.87', '87.1601':'87.16',
              '71.9033':'71.90', '15.2568':'15.26', '72.0544':'72.05', '72.6586':'72.66'}
    result = []
    for (title, _, script), duration in zip(order, seconds):
        for exact, rounded in spoken.items():
            script = script.replace(exact, rounded)
        result.append((title, duration, script))
    assert sum(t[1] for t in result) == 840
    return result


TALKS = talks()


def model_scene():
    s = base.Scene('세 비교 방식은 같은 생성기와 critic을 사용합니다', 4, 55,
                   'MODEL · 목적함수의 차이를 비교',
                   '구현: src/gan/baseline_model.py · G/D 기본 구조는 세 조건 공통', main_count=15)
    s.text(.8, 1.85, 11.6, .42, '생성기 G: 잠재 벡터 128 + 라벨 임베딩 32 → 특징 지도 → 회색조 이미지', 21, TEAL, True)
    stages = [('4 × 4', '256채널'), ('8 × 8', '128채널'), ('16 × 16', '64채널'),
              ('32 × 32', '32채널'), ('64 × 64', '1채널')]
    for i, (shape, channels) in enumerate(stages):
        x = .9 + i * 2.35
        s.rect(x, 2.65, 1.95, 1.25, PALE, rounded=True)
        s.text(x+.1, 2.82, 1.75, .38, shape, 23, NAVY, True, align='center')
        s.text(x+.1, 3.4, 1.75, .28, channels, 15, GRAY, align='center')
        if i < 4:s.arrow(x+2.02, 3.1, .25, .2)
    s.text(.9, 4.25, 11.5, .7,
           'critic D: 합성곱 → 256차원 특징 → 라벨과의 내적을 더한 연속 점수', 21, NAVY, True)
    s.rect(.8, 5.25, 11.7, .77, 'E6F3F1', rounded=True)
    s.text(1.0, 5.43, 11.3, .45,
           'L_D = mean D(fake,y) - mean D(real,y) + 10 × GP', 23, TEAL, True)
    s.text(.9, 6.35, 11.5, .35, 'GP: 입력 변화에 대한 critic 기울기의 크기를 조절하는 페널티', 17, GRAY)
    return s


def schedule_scene():
    s = base.Scene('추가 목적은 지연 후 선형으로 적용합니다', 7, 55,
                   'SCHEDULE · 초기 학습과 추가 목표의 균형',
                   'B2/B3-C의 다양성 최대 0.01 · B3-C만 문자 보존 최대 1.0 · 최적값 주장은 아님', main_count=15)
    s.text(.9, 1.85, 11.5, .45, '150 epoch까지 비활성 → 다음 150 epoch 선형 증가 → 최대값 유지', 22, TEAL, True)
    s.line(1.2, 4.0, 4.0, 4.0, GRAY, 3)
    s.line(4.0, 4.0, 7.0, 2.8, TEAL, 3)
    s.line(7.0, 2.8, 12.0, 2.8, TEAL, 3)
    for x, label in [(1.1,'0'),(3.75,'150'),(6.75,'300'),(11.3,'600 epoch')]:
        s.text(x, 4.2, 1.5, .3, label, 15, GRAY)
    s.text(8.3, 3.25, 3.5, .75, '두 가중치는 각자의\n최대값까지 증가합니다.', 18, GRAY)
    base.table(s, .9, 5.05, [3.6,2.6,2.6,2.6], [
        ['적용 강도', '150 epoch', '225 epoch', '300~600'],
        ['다양성 w_div', '0', '0.005', '0.01'],
        ['문자 보존 w_char', '0', '0.5', '1.0'],
    ], .48, 16)
    return s


def teacher_scene():
    s = base.Scene('Q2는 목표 글자를 확인하는 고정 보조 분류기입니다', 9, 55,
                   'TEACHER · 문자 보존 신호의 출처',
                   '학습 1,747장 / 검증 356장 공통 · 검증 macro · 독립 문헌 OCR 정확도가 아님', main_count=15)
    s.card(.85, 1.95, 5.6, 2.3, '글자 사진 → 185개 라벨 분류',
           '합성곱 특징 + 2 × 2 위치 정보 보존\n1,024차원 특징 → 분류층\n선택한 Q2: 46 epoch 체크포인트', size=18)
    s.card(6.85, 1.95, 5.6, 2.3, '같은 정정 자료의 Q1 / Q2 비교',
           '검증 macro 정확도\n70.0000% → 92.1622%\n+22.1622%p', size=20)
    s.rect(.85, 4.85, 11.6, 1.18, 'E6F3F1', rounded=True)
    s.text(1.05, 5.05, 11.2, .8,
           'Q2 가중치는 고정하고, 오차의 미분은 G로 전달합니다.\n남은 오답과 실패 글자가 있어, 최종 OCR 결과를 별도로 확인합니다.', 21, TEAL, True)
    return s


def modification_scene():
    s = base.Scene('개량 위치: 생성기의 손실 계산과 적용 일정',5,65,
                   'BEFORE / AFTER · 기준선과 바꾼 계산을 직접 비교',
                   '코드: baseline_train.py → scheduled_loss.py + content_loss.py → content_train.py',main_count=16)
    base.table(s,.75,1.9,[2.7,2.35,3.0,3.7],[
        ['바꾼 항목','기존 대조군','B2','B3-C'],
        ['생성기 학습 목표','적대적 손실','+ 다양성 손실','+ 다양성 + 문자 보존'],
        ['두 출력의 차이','비교 항 없음','2·4배 풀링 MAE','B2와 동일'],
        ['다양성 보상 상한','해당 항 없음','비율 0.1에서 제한','B2와 동일'],
        ['추가 항의 적용','없음','150~300 epoch 증가','B2 + 문자 강도 → 1.0'],
        ['목표 문자 확인','직접 손실 없음','직접 손실 없음','고정 Q2 교차 엔트로피'],
    ],.64,16)
    s.text(.9,6.25,11.5,.42,'G/D의 기본 층 구조는 공통이며, 학습시키는 계산 규칙을 바꿨습니다.',21,TEAL,True)
    return s


def diversity_scene():
    s = base.Scene('B2: 출력 차이를 계산하고 보상하는 방식을 변경',6,65,
                   'MODIFICATION 1 · 다중 해상도 + 보상 상한',
                   '구현: scheduled_loss.py · P2/P4는 평균 풀링 · MAE는 평균 절대 차이',main_count=16)
    s.text(.9,1.85,11.5,.5,'같은 글자 y에서 두 출력 생성: x1 = G(z1,y), x2 = G(z2,y)',22,NAVY,True)
    s.card(.85,2.6,5.6,1.8,'비교 대상','원래 픽셀만 비교 → 2배·4배 풀링한 두 크기 비교',size=17)
    s.card(6.85,2.6,5.6,1.8,'보상 범위','차이의 무제한 증가 보상 → r = 0.1에서 상한',size=17)
    s.rect(.85,4.7,11.6,.85,'E6F3F1',rounded=True)
    s.text(1.05,4.87,11.2,.5,'r = 평균{MAE(P2), MAE(P4)} / max(MAE(z1,z2), 0.000001)',20,TEAL,True)
    s.text(1.0,5.85,11.3,.48,'L_div = -mean(min(r, 0.1))   →   L_G = L_adv + w_div × L_div',22,NAVY,True)
    s.text(.9,6.5,11.5,.3,'다양성은 간접 신호입니다. 배경 변화나 다른 글자가 되는 문제는 별도로 확인합니다.',15,GRAY)
    return s


def content_scene():
    s = base.Scene('B3-C: 목표 문자 오차가 생성기로 돌아가도록 추가',8,70,
                   'MODIFICATION 2 · B2 위에 문자 보존 손실 연결',
                   'content_loss.py: Q2.eval(), requires_grad_(False) · 입력의 미분 경로는 유지',main_count=16)
    for x,w,title,body in [(.75,2.0,'생성기 G','같은 y, 다른 z'),
                           (3.4,2.3,'두 생성 사진','x1 / x2'),
                           (6.35,2.5,'고정 Q2','목표 글자 분류'),
                           (9.5,3.0,'목표 y와 비교','교차 엔트로피')]:
        s.card(x,1.95,w,1.7,title,body,size=16)
    for x in [2.9,5.85,9.0]:s.arrow(x,2.65,.3,.23)
    s.text(.9,4.0,11.5,.5,'추가 계산: L_char = [CE(Q2(x1),y) + CE(Q2(x2),y)] / 2',22,TEAL,True)
    s.rect(.8,4.85,11.7,.8,'E6F3F1',rounded=True)
    s.text(1.0,5.05,11.3,.45,'L_G = L_adv + w_div × L_div + w_char × L_char',23,TEAL,True)
    s.text(.9,6.0,11.5,.7,'수정 신호: 문자 오차 → 고정 Q2 → 생성 사진 → G 가중치\nQ2 자체를 고치지 않고, 잘못된 형태를 만드는 생성기를 고칩니다.',20)
    return s


def ocr_learning_scene():
    s = base.Scene('KR-TROCR: 생성 사진과 정답으로 디코더를 미세조정',9,65,
                   'GAN → OCR · 데이터셋을 통해 연결되는 학습',
                   'src/ocr/content_train.py · GAN/OCR 동시 역전파가 아닌 순차 학습 · 별도 LLM 보정 없음',main_count=16)
    for x,title,body in [(.8,'① 이미지·정답 쌍','원본 + 생성 + 문헌\n서로 다른 필체 → ‘가’'),
                          (5.0,'② 이미지 인코더','가중치 고정\n사진의 특징을 계산'),
                          (9.2,'③ 문자 디코더','가중치 미세조정\n정답 토큰을 내도록 학습')]:
        s.card(x,2.0,3.3,2.15,title,body,size=17)
    s.arrow(4.3,2.95);s.arrow(8.5,2.95)
    s.rect(.85,4.65,11.6,.8,'E6F3F1',rounded=True)
    s.text(1.05,4.84,11.2,.45,'예측 토큰과 정답 토큰의 오차 → 역전파 → 디코더 가중치 갱신',22,TEAL,True)
    s.text(.95,5.8,11.4,.42,'정답은 NFD 자모 토큰열 · 학습률 0.00002 · 16개 표본의 기울기 누적',19,NAVY,True)
    s.text(.95,6.4,11.4,.35,'기대 원리: 여러 모양을 같은 정답에 연결해 학습 → 실제 개선 여부는 문헌 CER로 확인',16,GRAY)
    return s


def recognition_scene():
    s = base.Scene('실제 출력: 같은 문장을 어떻게 다르게 읽었는가?',15,65,
                   'OCR OUTPUT · 저장된 예측의 변경 전·후',
                   '개선을 보여 주기 위해 선택한 사례 · 전체 판단은 39개 영역의 CER · 원문 출력을 그대로 제시',main_count=16)
    for i,(title,before,after) in enumerate(example_rows()):
        y = 1.85 + i*2.3
        s.rect(.75,y,11.85,2.05,PALE,rounded=True)
        s.text(.95,y+.12,9.15,.35,title+'  /  '+after['region_id'],17,TEAL,True)
        s.text(10.25,y+.12,2.1,.35,f'오류 {error_count(before)} → {error_count(after)}개',17,TEAL,True)
        for j,(label,text) in enumerate([('정답',after['reference']),('이전',before['prediction']),('이후',after['prediction'])]):
            s.text(.95,y+.65+j*.42,1.05,.32,label,16,NAVY,True)
            s.text(2.0,y+.65+j*.42,10.2,.37,text,18,NAVY)
    s.text(.95,6.6,11.4,.28,'공백 제외 편집 오류 비교 · 두 사례는 비교 범위가 다름 · 오독이 남아 있으며 모든 줄이 개선된 것은 아님',14,GRAY)
    return s


def build_scenes():
    old = base.build_scenes()
    scenes = [old[0],old[1],old[2],model_scene(),modification_scene(),diversity_scene(),schedule_scene(),
              content_scene(),ocr_learning_scene(),*old[6:11],recognition_scene(),old[11],*old[12:]]
    for index, scene in enumerate(scenes, 1):
        scene.index = index
        scene.seconds = TALKS[index-1][1] if index <= 16 else None
        # All inherited footer counters must reflect the inserted slides.
        scene.items = [item for item in scene.items
                       if not (item[0] == 'text' and item[1] == 11.9 and item[2] == 7.08)]
        label = f'{index:02d} / 16' if index <= 16 else f'부록 A{index-16}'
        scene.text(11.9,7.08,.9,.22,label,9,WHITE if scene.dark else GRAY)
        for pos, item in enumerate(scene.items):
            if item[0] != 'text':continue
            lines = [line.replace('학위논문 발표 · 10분','학위논문 발표 · 15분') for line in item[5]]
            scene.items[pos] = (*item[:5],lines,*item[6:])
    return scenes


def remap_questions():
    mapping = {1:[1],2:[2],3:[3,4],4:[5],5:[5,6,7],6:[8,'A3'],7:[9,10],
               8:[11,15],9:[12],10:[13,15],11:[14],12:[16]}
    result = []
    for group, question, answer, reference in base.QUESTIONS:
        refs = []
        for token in re.findall(r'A[1-4]|\d{1,2}', reference):
            for value in ([token] if token.startswith('A') else map(str, mapping[int(token)])):
                if value not in refs:refs.append(value)
        result.append((group,question,answer,' · '.join(refs)))
    return result


def guide_footer(canvas, doc):
    canvas.setFont('MG',8)
    canvas.setFillColor(colors.HexColor('#'+GRAY))
    canvas.drawString(48,25,'이동채 연구 이해 자료 · 처음부터 쉬운 해설')
    canvas.drawRightString(A4[0]-48,25,f'{doc.page} / {len(PAGES)}')


def write_guide():
    title = ParagraphStyle('guide_title',fontName='MGB',fontSize=19,leading=27,
                           textColor=colors.HexColor('#'+NAVY),spaceAfter=18,wordWrap='CJK')
    heading = ParagraphStyle('guide_heading',fontName='MGB',fontSize=12,leading=18,
                             textColor=colors.HexColor('#'+TEAL),spaceBefore=10,
                             spaceAfter=5,keepWithNext=True,wordWrap='CJK')
    body = ParagraphStyle('guide_body',fontName='MG',fontSize=11.2,leading=18.5,
                          textColor=colors.HexColor('#'+NAVY),spaceAfter=7,wordWrap='CJK')
    flow = [];plain = ['연구 이해 자료 — 처음부터 쉬운 해설',
                       '먼저 1~6쪽에서 개량 전후·OCR 학습·실제 결과를 확인한 뒤, 7~27쪽의 기초 해설을 읽으세요.\n']
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21);sec.page_height = Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(1.7)
    sec.left_margin = sec.right_margin = Cm(1.7)
    for name in ('Normal','Heading 1','Heading 2'):
        style = doc.styles[name]
        style.font.name = '맑은 고딕'
        style._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'),'맑은 고딕')
    doc.styles['Normal'].font.size = Pt(11.2)
    doc.styles['Normal'].paragraph_format.line_spacing = 1.3
    doc.styles['Normal'].paragraph_format.space_after = Pt(6)
    doc.styles['Heading 1'].font.size = Pt(19)
    doc.styles['Heading 2'].font.size = Pt(12)
    doc.core_properties.title = '연구 이해 자료 — 처음부터 쉬운 해설'
    doc.core_properties.author = '이동채'
    footer = sec.footer.paragraphs[0]
    footer.add_run('이동채 · 연구 이해 자료  |  ')
    field = OxmlElement('w:fldSimple');field.set(qn('w:instr'),'PAGE');footer._p.append(field)
    for index, (page_title, sections) in enumerate(PAGES):
        if index:flow.append(PageBreak());doc.add_page_break()
        flow.append(base.p(page_title,title));doc.add_heading(page_title,1)
        plain.extend(['\n'+'='*55,page_title,'='*55])
        for label, text in sections:
            flow.extend([base.p(label,heading),base.p(text,body)])
            doc.add_heading(label,2);doc.add_paragraph(text)
            plain.extend(['\n'+label,text])
    SimpleDocTemplate(str(base.OUT/(GUIDE+'.pdf')),pagesize=A4,leftMargin=48,rightMargin=48,
                      topMargin=42,bottomMargin=42).build(flow,onFirstPage=guide_footer,onLaterPages=guide_footer)
    doc.save(base.OUT/(GUIDE+'.docx'))
    (base.OUT/(GUIDE+'.txt')).write_text('\n'.join(plain),encoding='utf-8')


def validate(protected):
    prs = Presentation(base.OUT/PPTX)
    assert len(prs.slides) == 20 and len(TALKS) == 16
    assert sum(t[1] for t in TALKS) == 840
    for i, slide in enumerate(prs.slides):
        assert (slide._element.get('show') == '0') == (i >= 16)
        if i < 16:assert TALKS[i][2] in slide.notes_slide.notes_text_frame.text
        for shape in slide.shapes:
            assert shape.left >= 0 and shape.top >= 0
            assert shape.left+shape.width <= prs.slide_width+30
            assert shape.top+shape.height <= prs.slide_height+30
    for name, expected in [(PDF,20),(GUIDE+'.pdf',len(PAGES))]:
        with pymupdf.open(base.OUT/name) as pdf:
            assert len(pdf) == expected,(name,len(pdf),expected)
            assert all(page.get_text().strip() and '\x00' not in page.get_text() for page in pdf)
            if name.startswith(GUIDE):
                for i,page in enumerate(pdf):
                    assert PAGES[i][0].split('. ',1)[1] in page.get_text()
            previews = BUILD/('slides' if name == PDF else 'guide')
            previews.mkdir(exist_ok=True)
            columns = 4;rows = (len(pdf)+columns-1)//columns
            grid = Image.new('RGB',(1720,rows*(250 if name==PDF else 580)),'#DDE4EB')
            for i,page in enumerate(pdf):
                page.get_pixmap(matrix=pymupdf.Matrix(1.4,1.4)).save(previews/f'{i+1:02d}.png')
                with Image.open(previews/f'{i+1:02d}.png') as img:
                    img.thumbnail((420,240 if name==PDF else 570))
                    grid.paste(img,((i%columns)*430+5,(i//columns)*(250 if name==PDF else 580)+5))
            grid.save(BUILD/('slide_contact_sheet.png' if name==PDF else 'guide_contact_sheet.png'))
    for path, digest in protected.items():
        assert base.sha(base.ROOT/path) == digest, f'Protected file changed: {path}'
    with pymupdf.open(base.OUT/'디펜스_예상질문_답변_기술발표.pdf') as pdf:
        assert all('\x00' not in page.get_text() for page in pdf)
    record = {'main_slides':16,'hidden_backup_slides':4,'speaking_seconds':840,'reserve_seconds':60,
              'guide_pages':len(PAGES),'guide_chapters':len(PAGES),'guide_characters':sum(len(t) for _,ss in PAGES for _,t in ss),
              'thesis_base':str(HWP.relative_to(base.ROOT)), 'protected_files_unchanged':protected,
              'notes_match_script':True,'slide_shapes_within_canvas':True,
              'reference_pdf':'Shared scene description; not a native PowerPoint export',
              'sources':{p:base.sha(base.ROOT/p) for p in {*base.SOURCES.values(),*EXTRA_SOURCES}},
              'recognition_examples':[{'comparison':label,'region_id':before['region_id'],
                  'before_model':before['model'],'after_model':after['model'],
                  'reference':before['reference'],'before_prediction':before['prediction'],
                  'after_prediction':after['prediction'],'before_errors':error_count(before),
                  'after_errors':error_count(after)} for label,before,after in example_rows()],
              'generator_sources':{p:base.sha(base.ROOT/p) for p in (
                  'src/create_defense_materials_revised.py','src/defense_beginner_guide.py','src/defense_revision_details.py',
                  'src/create_defense_materials.py','src/defense_content.py')},
              'outputs':{p.name:base.sha(p) for p in base.OUT.iterdir()
                         if p.is_file() and str(p.relative_to(base.ROOT)) not in protected}}
    (BUILD/'verification.json').write_text(json.dumps(record,ensure_ascii=False,indent=2),encoding='utf-8')
    print(json.dumps({k:v for k,v in record.items() if not isinstance(v,dict)},ensure_ascii=False))


def main(refresh=False):
    BUILD.mkdir(parents=True,exist_ok=True)
    new_names = [PPTX,PDF,SCRIPT,GUIDE+'.pdf',GUIDE+'.docx',GUIDE+'.txt',
                 '디펜스_예상질문_답변_기술발표.pdf','디펜스_예상질문_답변_기술발표.docx','사용안내_최신.txt']
    if any((base.OUT/name).exists() for name in new_names):
        if not refresh:
            raise FileExistsError('Inspect current revised files before regenerating')
        previous = json.loads((BUILD/'verification.json').read_text(encoding='utf-8'))
        for name in new_names:
            assert base.sha(base.OUT/name) == previous['outputs'][name], 'Edited deliverable: '+name
        protected = previous['protected_files_unchanged']
        for path, digest in protected.items():
            assert base.sha(base.ROOT/path) == digest, 'Changed protected file: '+path
    else:
        protected = {str(p.relative_to(base.ROOT)):base.sha(p) for p in [*base.OUT.glob('*'),HWP] if p.is_file()}
    thesis_text = extract(HWP)
    assert '71.9033' in thesis_text and 'B3-C' in thesis_text
    (BUILD/'thesis_base_text.txt').write_text(thesis_text,encoding='utf-8')
    pdfmetrics.registerFont(TTFont('MG',str(base.FONT)))
    pdfmetrics.registerFont(TTFont('MGB',str(base.BOLD)))
    base.render_deck(build_scenes(),talks=TALKS,pptx_name=PPTX,pdf_name=PDF,script_name=SCRIPT)
    write_guide()
    base.write_questions(questions=remap_questions(),filename_suffix='_기술발표')
    usage = '''현재 사용할 발표 자료

1. GAN_OCR_15분_기술발표.pptx
이전 쉬운 15분 발표를 대신하는 기술 발표 버전입니다.
본발표 16장, 목표 14분 + 전환·여유 1분이며 질의응답용 부록 4장은 숨김입니다.
5~8장: GAN 변경 전후 비교, B2 실제 계산, 일정과 B3-C 역전파 경로입니다.
9장: 생성 사진과 정답으로 KR-TROCR 디코더를 미세조정하는 방법입니다.
11~15장: 증강 효과, 생성 지표, 전체 변화, 직접 비교와 실제 인식 문장 예시입니다.
각 슬라이드 메모와 발표대본_15분_기술발표.txt에 읽을 수 있는 대본이 있습니다.

2. 연구이해_처음부터_쉬운해설.pdf / .docx / .txt
이전 5쪽 요약보다 쉽고 자세한 27개 주제의 해설입니다.
PDF는 주제별 한 쪽씩 27쪽입니다. 먼저 1~6쪽의 핵심 보완을 읽으세요.
1~3쪽: GAN의 개량 위치, 기존 계산과 B2/B3-C의 차이, 실제 코드 경로.
4쪽: KR-TROCR 학습 과정과 바뀌는 가중치. 5쪽: 효과를 비교한 기준과 수치.
6쪽: 저장된 실제 문장의 인식 전후. 7~27쪽: 용어와 기초 개념의 쉬운 해설.
용어 설명 → 연구에서 쓰는 방식 → 확인 질문과 답으로 연결합니다.
수치 예제 중 ‘설명용’이라고 적힌 값은 실제 실험 결과가 아닙니다.

3. 디펜스_예상질문_답변_기술발표.pdf / .docx
기존 40개 질문의 슬라이드 참조를 새 기술 발표에 맞췄습니다.

논문 편집 기준: docs/2025254003 이동채 _ 메인논문.hwp
이번 작업에서 HWP 본문과 양식, 실험 결과는 변경하지 않았습니다.
기술 발표와 대본·쉬운 해설·관련 질문지는 이번 보완을 반영했습니다.
기존 5쪽 자료 대신 새로운 쉬운 해설을 학습용으로 사용하세요.

확인용 PDF는 PPT와 같은 레이아웃 데이터로 만든 참고 문서입니다.
PowerPoint가 설치되지 않아 실제 Office 렌더링은 확인하지 못했습니다.
발표 PC에서 PPT의 글자 배치를 확인하고 초시계로 연습하세요.
실제 말하기 속도에 따라 시간은 달라집니다.
'''
    (base.OUT/'사용안내_최신.txt').write_text(usage,encoding='utf-8')
    validate(protected)


if __name__ == '__main__':
    parser = argparse.ArgumentParser()
    parser.add_argument('--refresh',action='store_true',help='Regenerate only hash-matched, unedited deliverables')
    main(refresh=parser.parse_args().refresh)
