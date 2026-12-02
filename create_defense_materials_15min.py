"""Create a conversational 15-minute deck without changing prior deliverables."""

import json
import re

import pymupdf
from PIL import Image
from pptx import Presentation
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

from src import create_defense_materials as base
from src.defense_content_15min import TALKS

BUILD = base.ROOT / 'outputs/defense_materials_15min'
PPTX = 'GAN_OCR_15분_발표.pptx'
PDF = 'GAN_OCR_15분_확인용.pdf'
SCRIPT = '발표대본_15분_쉬운설명.txt'
NAVY, TEAL, AMBER, GRAY, PALE, WHITE = (
    base.NAVY, base.TEAL, base.AMBER, base.GRAY, base.PALE, base.WHITE
)


def build_scenes():
    scenes = []

    def new(title, section, source='', dark=False):
        index = len(scenes) + 1
        scene = base.Scene(title, index, TALKS[index - 1][1], section,
                           source, dark=dark, main_count=16)
        scenes.append(scene)
        return scene

    def takeaway(scene, text, y=5.95):
        scene.rect(.65, y, 12.0, .72, PALE, rounded=True)
        scene.text(.9, y + .16, 11.5, .43, text, 20, TEAL, True)

    s = new('연구 소개', '15분 발표', dark=True)
    s.text(.8, .7, 11.7, .45, '손글씨를 더 잘 읽기 위한 연구', 22, '80D1CB', True)
    s.text(.8, 1.6, 11.7, 1.6, 'GAN으로 글자 사진을 만들고,\nOCR 학습에 활용하기', 36, WHITE, True)
    s.text(.85, 3.65, 11.5, .95, '기존 방식은 무엇인가 → 무엇을 바꿨는가 → 어떤 변화가 있었는가', 21, WHITE)
    s.text(.85, 5.5, 11.5, .85, '이동채  |  GAN 개량을 통한 KR-TROCR 성능 개선 연구\n발표 14분 + 전환·여유 1분', 18, 'A8BACB')

    s = new('글씨가 달라지면 컴퓨터가 헷갈립니다', '01 · 연구를 시작한 이유')
    for x, label, body in [
        (.7, '사람마다 다른 필체', '획의 굵기와 길이,\n글자의 기울기가 다릅니다.'),
        (4.85, '배우지 못한 모양', '자료에 없던 글씨는\n잘못 읽을 수 있습니다.'),
        (9.0, '자료를 모으는 비용', '글자마다 다양한 사진을\n직접 모으기 어렵습니다.'),
    ]:
        s.card(x, 2.25, 3.6, 2.35, label, body, size=18)
    takeaway(s, '기존 글자 사진을 바탕으로, 학습용 사진을 더 만들 수 있을까?')

    s = new('OCR은 사진을 문자로 바꾸는 기술입니다', '02 · OCR이 하는 일',
            '현재 평가는 사람이 정한 문헌 줄 영역 39개를 대상으로 수행')
    for x, label, body in [(.8, '① 글씨 사진', '손글씨가 담긴\n사진을 입력합니다.'),
                           (5.0, '② 글자 읽기', 'KR-TROCR이\n문자를 인식합니다.'),
                           (9.2, '③ 텍스트 저장', '읽은 내용을\n.txt로 저장합니다.')]:
        s.card(x, 2.2, 3.3, 2.4, label, body, size=19)
    s.arrow(4.3, 3.2);s.arrow(8.5, 3.2)
    takeaway(s, '이번 연구는 두 번째 단계, ‘글자를 잘 읽도록 학습시키기’에 집중했습니다.')

    s = new('GAN은 글자 사진을 만드는 모델입니다', '03 · 기존 GAN의 원리',
            '기존 비교 모델: 문자 조건부 WGAN-GP · 평가 점수는 OCR 인식 정확도와 다름')
    s.card(.85, 2.1, 4.8, 2.4, '생성기: 사진을 만드는 역할',
           '글자 사진을 만듭니다.\n평가를 보고 만드는 방법을 바꿉니다.', size=20)
    s.card(7.65, 2.1, 4.8, 2.4, '평가 모델: 사진을 비교하는 역할',
           '실제 사진과 만든 사진을 비교합니다.\n만든 사진에 점수를 줍니다.', size=19)
    s.arrow(5.9, 2.85, 1.35, .4)
    s.text(5.65, 3.6, 1.85, .45, '사진 전달', 17, TEAL, True, align='center')
    s.text(.9, 4.9, 11.5, .7, '반복 과정: 사진 만들기 → 평가 받기 → 다음 사진을 더 잘 만들기', 23, NAVY, True)
    takeaway(s, '두 역할이 함께 배우면서, 실제 자료와 비슷한 사진을 만듭니다.')

    s = new('‘가’를 정하고, 모양은 조금씩 바꿉니다', '04 · 글자 조건과 모양 변화',
            '실제 대조군 생성 파일의 예시 · 같은 글자 라벨, 서로 다른 입력값')
    s.card(.8, 1.95, 5.7, 1.85, '만들 글자 지정', '예: 정답이 ‘가’인 사진을 만듭니다.', size=20)
    s.card(6.8, 1.95, 5.7, 1.85, '모양을 바꾸는 값 입력', '다른 값을 넣어 여러 사진을 만듭니다.', size=19)
    glyphs = sorted((base.ROOT / 'data/generated/b3c_control_clean/가').glob('*.png'))
    if len(glyphs) < 4:
        raise FileNotFoundError('Expected four preserved generated 가 examples')
    for i, path in enumerate(glyphs[:4]):
        x = 2.6 + i * 2.15
        s.rect(x - .1, 4.05, 1.75, 1.75, PALE)
        s.image(path, x, 4.15, 1.55, 1.55)
    takeaway(s, '문제는, 값을 바꿔도 비슷한 글씨만 나올 수 있다는 점입니다.')

    s = new('양만 늘리지 말고, 두 가지를 확인했습니다', '05 · 개량의 목표')
    s.card(.85, 2.15, 5.65, 2.7, '목표 1. 같은 글자를 다양하게',
           '복사한 것 같은 사진 대신\n서로 다른 모양이 나오도록 유도합니다.\n다양성을 조절한 방식: B2', size=20)
    s.card(6.85, 2.15, 5.65, 2.7, '목표 2. 목표 글자는 그대로',
           '모양이 변해도 ‘가’가 ‘나’가 되면 안 됩니다.\n목표 글자인지 확인하는 신호를 더합니다.\n문자 보존을 추가한 방식: B3-C', size=19)
    takeaway(s, '다양하게 만들기와 글자를 지키기를 함께 다루는 방향입니다.')

    s = new('첫 번째 변경: 같은 글자를 다르게 만들기', '06 · B2의 변경 방법',
            'B2: 두 해상도의 출력 차이 비교 + 보상 상한 · 구체적인 계산식은 부록 A1')
    for x, label, body in [
        (.8, '① 두 사진 만들기', '같은 글자에 다른 값을 넣어\n사진 두 장을 만듭니다.'),
        (5.0, '② 모양 차이 비교', '사진을 두 크기로 줄여\n전체적인 차이를 비교합니다.'),
        (9.2, '③ 차이를 내도록 학습', '비슷한 결과만 반복하면\n더 다르게 만들도록 유도합니다.'),
    ]:
        s.card(x, 2.1, 3.3, 2.65, label, body, size=18)
    s.arrow(4.3, 3.1);s.arrow(8.5, 3.1)
    takeaway(s, '차이에 대한 보상은 한도를 둡니다. 지나친 변화만 추구하지 않도록 했습니다.')

    s = new('처음부터 어렵게 시키지 않고, 천천히 적용', '07 · 개량 항의 적용 순서',
            '한 번 전체 자료를 학습하는 것을 1 epoch라고 함 · 적용 강도는 150회 동안 선형 증가')
    for x, label, body, accent in [
        (.8, '처음 150회', '기본 GAN 학습만 진행\n글자 사진의 바탕을 배웁니다.', GRAY),
        (5.0, '다음 150회', '추가 목표의 강도를\n조금씩 높입니다.', TEAL),
        (9.2, '나머지 300회', '정해 둔 강도를 유지하며\n총 600회까지 학습합니다.', AMBER),
    ]:
        s.card(x, 2.25, 3.3, 2.6, label, body, accent=accent, size=18)
    s.arrow(4.3, 3.3);s.arrow(8.5, 3.3)
    takeaway(s, '갑자기 강한 조건을 주지 않고, 기본 학습 뒤에 단계적으로 더했습니다.')

    s = new('두 번째 변경: 다른 글자가 되지 않게 확인', '08 · B3-C의 문자 보존',
            'Q2는 고정 · 생성기로 학습 신호 전달 · Q2의 검증 정확도는 문헌 OCR 정확도가 아님')
    for x, label, body in [
        (.8, '① ‘가’ 사진 생성', '생성기가 목표 글자의\n사진을 만듭니다.'),
        (5.0, '② 글자 확인', '미리 학습한 확인 모델이\n목표 글자인지 점검합니다.'),
        (9.2, '③ 생성 방법 수정', '틀렸다면 생성기에\n수정할 신호를 줍니다.'),
    ]:
        s.card(x, 2.15, 3.3, 2.6, label, body, size=18)
    s.arrow(4.3, 3.2);s.arrow(8.5, 3.2)
    takeaway(s, '확인 모델은 그대로 두고, 사진을 만드는 생성기를 바꿉니다.')

    s = new('만든 사진을 원본과 함께 학습시켰습니다', '09 · GAN에서 OCR로 연결',
            'GAN은 원본만 학습 · 생성 사진은 다시 GAN 학습에 넣지 않음 · 별도 LLM 보정 없음')
    s.card(.8, 1.95, 3.3, 1.85, '원본 사진', 'GAN이 배울 재료', size=20)
    s.card(5.0, 1.95, 3.3, 1.85, 'GAN으로 생성', '같은 글자의 추가 사진', size=20)
    s.card(9.2, 1.95, 3.3, 1.85, '학습 자료 선별', '같은 기준으로 후보 선택', size=19)
    s.arrow(4.3, 2.7);s.arrow(8.5, 2.7)
    s.rect(.8, 4.4, 11.7, 1.0, NAVY, rounded=True)
    s.text(1.05, 4.62, 11.2, .55, '원본 + 생성 사진 + 실제 문헌 → KR-TROCR 학습 → 읽은 결과를 .txt로 저장', 20, WHITE, True)
    takeaway(s, '사진 생성에서 끝내지 않고, OCR의 실제 읽기 결과까지 비교했습니다.')

    s = new('비교 자료와 학습 조건을 맞췄습니다', '10 · 마지막 비교의 기준',
            '최종 비교: 대조군 · B2 · B3-C / 생성 글자별 공통 수량 / 문헌 표본 비중 25%')
    base.table(s, .85, 1.95, [4.15, 3.45, 3.9], [
        ['비교 항목', '세 조건에 공통으로 적용', '이유'],
        ['GAN 학습 원본', '2,448장 · 185개 글자', '같은 출발점'],
        ['OCR용 생성 사진', '각 1,522장', '사진 수의 영향 통제'],
        ['실제 문헌 줄', '102줄 · 학습 표본 비중 25%', '문헌 비중 통제'],
        ['평가 영역', '같은 문헌 줄 영역 39개', '같은 시험 자료'],
    ], .65, 17)
    takeaway(s, '‘사진이 더 많아서 좋아진 것인가?’와 구분해서 비교하려고 했습니다.')

    s = new('만든 사진을 더했더니, 오류가 줄었습니다', '11 · 초기 실험에서 본 증강 효과',
            '초기 비교 · 공백 제외 CER · 동일한 평가 영역 · 대조군 결과도 함께 제시')
    s.text(.9, 1.8, 11.5, .5, 'CER = 잘못 읽은 정도를 나타내는 값입니다. 낮을수록 좋습니다.', 20, GRAY)
    base.bars(s, .9, 2.6, 11.55, ['원본만 학습', '기본 GAN 추가', 'B2 GAN 추가'],
              [85.4985, 82.3263, 83.2326], 100, highlight=2)
    s.text(.95, 5.1, 11.4, .55, '원본만 학습한 경우 → B2 사진을 더한 경우: 2.27%p 감소', 25, TEAL, True)
    takeaway(s, '초기 비교에서는 GAN 생성 사진을 학습에 더했을 때 오류가 줄었습니다.')

    s = new('검사를 통과한 사진이 더 많아졌습니다', '12 · 생성 자료에서 관찰한 변화',
            '각 4,625장 생성 후, 같은 고정 OCR 기준으로 자동 선별 · 사람 검수 정확도 아님')
    s.text(.9, 1.85, 11.5, .5, '같은 기준에서 학습에 쓸 후보로 남은 사진 수', 21, GRAY)
    base.bars(s, .9, 2.6, 11.55, ['기본 대조 방식', 'B2: 다양성 조절', 'B3-C: 문자 보존'],
              [1799, 1879, 2182], 2500, unit='장', highlight=2, decimals=0)
    s.text(.95, 5.1, 11.4, .55, 'B3-C에서 대조 방식보다 383장이 더 남았습니다.', 25, TEAL, True)
    takeaway(s, '자동 선별의 변화입니다. 최종 효과는 OCR 학습 뒤의 오류율로 확인합니다.')

    s = new('전체 과정을 적용한 뒤에도 오류가 줄었습니다', '13 · 초기 모델부터 최종 시스템까지',
            '전체 과정의 결합 성과: OCR 미세조정 · GAN 증강 · 문헌 학습 · 자료 정정 포함')
    base.bars(s, .85, 1.95, 8.8,
              ['초기 모델', '원본 추가 학습', 'B2 증강 학습', '문헌 학습 포함', '최종 B3-C'],
              [87.1601, 85.4985, 83.2326, 72.8097, 71.9033], 100, highlight=4)
    s.rect(9.85, 2.05, 2.65, 3.55, PALE, rounded=True)
    s.text(10.05, 2.4, 2.2, .5, '15.26%p', 25, TEAL, True, align='center')
    s.text(10.05, 3.05, 2.2, .5, '오류율 감소', 18, NAVY, True, align='center')
    s.text(10.05, 4.0, 2.2, 1.1, '편집 오류\n577 → 476개', 19, NAVY, align='center')
    takeaway(s, '전체 과정의 성과이며, 이 차이를 GAN 개량 하나의 효과로 해석하지 않습니다.')

    s = new('마지막으로, 같은 조건의 결과를 비교했습니다', '14 · 최종 개량 방식의 직접 비교',
            '최종 39개 영역 평가 · 단일 seed · 실제 OCR 업데이트 998 / 998 / 997회')
    base.table(s, .85, 2.0, [4.0, 2.5, 2.5, 2.5], [
        ['오류율: 낮을수록 좋음', '대조군', 'B2', 'B3-C'],
        ['공백 제외 CER', '72.05%', '72.66%', '71.90%'],
        ['공백 포함 CER', '64.87%', '64.52%', '64.87%'],
    ], .8, 20)
    s.text(.95, 4.9, 11.4, .85, 'B3-C는 공백 제외 편집 오류가 대조군보다 1개 적었습니다.\n공백을 포함하면 대조군과 같습니다.', 23, NAVY, True)
    takeaway(s, '전체 향상과 마지막 개량 항의 작은 차이를 구분해 설명합니다.')

    s = new('핵심은 ‘다양하게 만들고, 글자는 지키기’입니다', '15 · 연구 정리', dark=True)
    for i, (label, body) in enumerate([
        ('무엇을 바꿨나', '같은 글자의 모양 차이를 유도하고, 목표 글자를 확인하는 신호를 더했습니다.'),
        ('어떤 효과를 봤나', '초기 증강 비교와 전체 학습 과정에서 OCR 오류가 줄어드는 것을 관찰했습니다.'),
        ('앞으로 무엇을 하나', '실제 필체·문자·문헌을 늘리고, 반복 실험으로 같은 경향인지 확인합니다.'),
    ]):
        y = 2.0 + i * 1.35
        s.text(.85, y, 3.05, .5, label, 23, '80D1CB', True)
        s.text(4.0, y, 8.45, .95, body, 22, WHITE)
    s.text(.9, 6.35, 11.5, .42, '사진을 만드는 단계부터, 실제 글자를 읽는 결과까지 연결해 확인했습니다.', 20, 'A8BACB')

    backups = base.build_scenes()[12:]
    for i, scene in enumerate(backups, 17):
        scene.index = i
    return scenes + backups


def remap_questions():
    mapping = {1:[1], 2:[2,6], 3:[4,5], 4:[6], 5:[7,8], 6:[9],
               7:[10,11], 8:[12], 9:[13], 10:[14], 11:[15], 12:[16]}
    result = []
    for category, question, answer, reference in base.QUESTIONS:
        refs = []
        for token in re.findall(r'A[1-4]|\d{1,2}', reference):
            mapped = [token] if token.startswith('A') else [str(n) for n in mapping[int(token)]]
            refs.extend(value for value in mapped if value not in refs)
        result.append((category, question, answer, ' · '.join(refs)))
    return result


def validate_and_preview(protected_before):
    prs = Presentation(base.OUT / PPTX)
    assert len(prs.slides) == 20
    assert sum(t[1] for t in TALKS) == 840
    for index, slide in enumerate(prs.slides):
        assert (slide._element.get('show') == '0') == (index >= 16)
        assert slide.notes_slide.notes_text_frame.text.strip()
        if index < 16:
            assert TALKS[index][2] in slide.notes_slide.notes_text_frame.text
        for shape in slide.shapes:
            assert shape.left >= 0 and shape.top >= 0
            assert shape.left + shape.width <= prs.slide_width + 30
            assert shape.top + shape.height <= prs.slide_height + 30
    with pymupdf.open(base.OUT / PDF) as doc:
        assert len(doc) == 20
        assert all(p.get_text().strip() and '\x00' not in p.get_text() for p in doc)
        previews = BUILD / 'slide_previews'
        previews.mkdir(exist_ok=True)
        grid = Image.new('RGB', (1720, 1250), '#DDE4EB')
        for i, page in enumerate(doc):
            page.get_pixmap(matrix=pymupdf.Matrix(1.4, 1.4)).save(previews / f'{i+1:02d}.png')
            with Image.open(previews / f'{i+1:02d}.png') as img:
                img.thumbnail((420, 240))
                grid.paste(img, ((i % 4) * 430 + 5, (i // 4) * 250 + 5))
        grid.save(BUILD / 'slide_contact_sheet.png')
    for path, original_hash in protected_before.items():
        assert base.sha(base.ROOT / path) == original_hash, f'Protected file changed: {path}'
    question_path = base.OUT / '디펜스_예상질문_답변_15분.pdf'
    with pymupdf.open(question_path) as doc:
        assert all(p.get_text().strip() and '\x00' not in p.get_text() for p in doc)
        question_pages = len(doc)
    verification = {
        'main_slides': 16, 'hidden_backups': 4, 'target_seconds': 840,
        'reserve_seconds': 60, 'questions': 40, 'question_pages': question_pages,
        'speaker_script_characters': sum(len(t[2]) for t in TALKS),
        'slide_shapes_within_canvas': True, 'notes_match_script': True,
        'pdf_kind': 'Shared scene layout reference; not a PowerPoint export',
        'protected_files_unchanged': protected_before,
        'source_sha256': {v:base.sha(base.ROOT/v) for v in base.SOURCES.values()},
        'new_files': {p.name:base.sha(p) for p in base.OUT.iterdir()
                      if p.name not in {base.ROOT.joinpath(k).name for k in protected_before}},
    }
    (BUILD / 'verification.json').write_text(json.dumps(verification, ensure_ascii=False, indent=2), encoding='utf-8')
    (BUILD / 'content.json').write_text(json.dumps({'talks':TALKS, 'questions':remap_questions()},
                                                  ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({k:v for k,v in verification.items() if not isinstance(v, dict)}, ensure_ascii=False))


def main():
    BUILD.mkdir(parents=True, exist_ok=True)
    names = [PPTX, PDF, SCRIPT, '디펜스_예상질문_답변_15분.pdf',
             '디펜스_예상질문_답변_15분.docx', '사용안내_15분.txt']
    if any((base.OUT/name).exists() for name in names):
        raise FileExistsError('Inspect existing 15-minute deliverables before replacing')
    protected = [*base.OUT.glob('*'), base.ROOT/'docs/학위논문_이동채_작성본.hwp',
                 base.ROOT/'docs/학위논문_이동채_한글양식.pdf']
    before = {str(p.relative_to(base.ROOT)):base.sha(p) for p in protected if p.is_file()}
    pdfmetrics.registerFont(TTFont('MG', str(base.FONT)))
    pdfmetrics.registerFont(TTFont('MGB', str(base.BOLD)))
    scenes = build_scenes()
    base.render_deck(scenes, talks=TALKS, pptx_name=PPTX, pdf_name=PDF, script_name=SCRIPT)
    base.write_questions(questions=remap_questions(), filename_suffix='_15분')
    usage = '''15분 발표 자료 안내

이번 발표에는 GAN_OCR_15분_발표.pptx를 사용하세요.
본발표 16장: 목표 14분 + 전환·여유 1분입니다. 수식 설명용 부록 4장은 숨김 상태입니다.
발표대본_15분_쉬운설명.txt의 문장을 PPT 메모에도 넣었습니다.
말하기 순서: OCR → 기존 GAN → 다양성 조절 → 문자 보존 → 학습 연결 → 실제 결과.
슬라이드 제목을 먼저 말하고, 그림을 가리키며 대본의 흐름을 설명하세요.
‘생성기’는 사진을 만드는 역할, ‘문자 보존’은 목표 글자를 지키는 과정으로 풀어 썼습니다.

결과 수치는 소수 둘째 자리로 읽습니다. CER은 잘못 읽은 정도이며, 낮을수록 좋습니다.
초기 증강 효과 85.50% → 83.23%와 전체 과정의 변화 87.16% → 71.90%를 구분하세요.
전체 변화는 여러 학습·자료 개선이 합쳐진 결과입니다.
마지막 직접 비교의 공백 제외 차이는 대조군 대비 편집 오류 1개, 공백 포함은 동률입니다.

질문지는 디펜스_예상질문_답변_15분.pdf 또는 .docx를 사용하세요.
기존 질문 40개의 답변은 유지하고, 관련 슬라이드 번호를 새 발표에 맞췄습니다.
기존 연구이해_5페이지_요약.pdf는 그대로 사용하면 됩니다.
10분 버전은 이전 자료로 보존했습니다.

GAN_OCR_15분_확인용.pdf는 같은 레이아웃에서 만든 확인용 PDF입니다.
PowerPoint가 설치되지 않아 실제 PowerPoint에서 내보낸 PDF는 아닙니다.
발표할 PC에서 PPT를 열고 글자 배치를 확인한 뒤, 초시계로 두 번 이상 연습하세요.
목표 시간은 개인의 말하기 속도에 따라 달라집니다. 부록은 본발표 시간에 포함하지 않습니다.
논문 HWP·PDF와 실험 자료는 수정하지 않았습니다.
'''
    (base.OUT/'사용안내_15분.txt').write_text(usage, encoding='utf-8')
    validate_and_preview(before)


if __name__ == '__main__':
    main()
