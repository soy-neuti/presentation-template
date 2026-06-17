import os
from google.oauth2.service_account import Credentials
from googleapiclient.discovery import build

SCOPES = ['https://www.googleapis.com/auth/drive', 'https://www.googleapis.com/auth/presentations']
creds = Credentials.from_service_account_file(r'c:\ws_soy\ws_rv\web-rev\credentials.json', scopes=SCOPES)
slides_service = build('slides', 'v1', credentials=creds)

# Create presentation
body = {'title': '도서관, 민주주의 플랫폼 (통합 기조발제안)'}
presentation = slides_service.presentations().create(body=body).execute()
presentation_id = presentation.get('presentationId')
print(f"Created Presentation ID: {presentation_id}")
print(f"URL: https://docs.google.com/presentation/d/{presentation_id}/edit")

slides_data = [
    {
        "title": "도서관, 민주주의 플랫폼",
        "subtitle": "전환의 시대, 도서관의 정의를 다시 쓰다\n국회토론회 기조발제 통합안"
    },
    {
        "title": "폭설이 내리던 날, 콩죽 한 그릇",
        "content": "이태원 유가족과 시민들이 폭설을 뚫고 도서관에 모였습니다.\n따끈한 콩죽을 나누며 『작별하지 않는다』를 낭독했습니다.\n그날 도서관에 남은 건, 한 사람의 일상이 돌아오기 시작한 자리였습니다.\n\n[이미지 자리: 콩죽 낭독회 사진 - 권한 확인 후 삽입 예정]"
    },
    {
        "title": "왜 도서관이었을까?",
        "content": "추도식장도, 복지관도 아닌 동네 도서관.\n현행 도서관법은 공공도서관을 '정보이용·독서·문화·평생학습 시설'로 규정합니다.\n하지만 그 콩죽의 자리는, 기존의 법적 정의 어디에도 없습니다.\n우리는 이 거대한 인프라를 '문화시설'이라는 한 칸에 가둬두고 있습니다."
    },
    {
        "title": "AI/LLM 시대의 진짜 정보력",
        "content": "답이 빨라질수록 필요한 것은 함께 질문하고, 판단하고, 공론화하는 힘입니다.\n지식은 전달(제공)되는 명사가 아니라 작동하는 동사여야 합니다.\n\nAI의 답을 소비하는 곳이 아니라,\n시민이 질문을 만들고 서로 검증하며 공론으로 키우는 플랫폼."
    },
    {
        "title": "플랫폼의 조건: 환대와 자기조직화",
        "content": "도서관은 이용자를 왕처럼 모시지 않습니다.\n손님으로 대접하기보다, 함께 만드는 시민으로 초대합니다.\n\n- 컬렉션 버스킹: 삶터로 나가 사람을 만나는 아웃리치 (5,947명, 4,552km)\n- 자조모임과 마을포럼: 서로 다른 경험이 공론이 되는 자리\n- 단 하나의 원칙: 하나의 합의된 결론을 내리지 않는다."
    },
    {
        "title": "세계는 이미 변하고 있습니다",
        "content": "공간의 디자인이 아니라, 민주주의의 작동 조건을 디자인합니다.\n\n- 콜롬비아 메데인 도서관공원: 소외 지역에 배치된 교육·문화 공간\n- 덴마크 Dokk1: 도서관과 시민서비스를 묶은 도시의 거실\n- 핀란드 Oodi: 핀란드 도서관법은 '능동적 시민권, 민주주의, 표현의 자유'를 목적에 명시\n\n[이미지 자리: 메데인, Dokk1, Oodi 사진 - 권한 확인 후 삽입 예정]"
    },
    {
        "title": "공간의 언어를 바꾸다",
        "content": "관리의 언어에서 환대의 언어로 전환해야 합니다.\n\n- 대출권수, 장서량, 정숙 규범\n  ↓\n- 환대, 시민 자기조직화 지원, 공론과 숙의, 지역의 변화"
    },
    {
        "title": "제도적 스위치: 도서관법의 전환",
        "content": "도서관은 시민이 만나고, 묻고, 스스로 도모하는 자리.\n\n1. 도서관법 목적에 '민주주의·시민참여·공론장' 명시\n2. 운영평가에 '시민 자기조직화 지원' 축 신설\n3. 사서 직무에 지역사회 매개 반영\n\n지금 필요한 것은 더 많은 프로그램이 아니라, 이 역할을 가능하게 하는 법과 제도입니다."
    },
    {
        "title": "다시, 그 자리로",
        "content": "식기 전에 건넨 콩죽 한 그릇.\n위로받던 유가족은 자원활동을 이어가 글로벌 북토크를 열었습니다.\n\n도서관에서의 작은 환대가 공공의 연대로 확장되는 기적.\n이것이 도서관이 풀뿌리 민주주의의 플랫폼인 증거입니다."
    }
]

requests = []

# Update first slide
# First slide is automatically created. We need to find its ID.
slides = presentation.get('slides', [])
first_slide_id = slides[0].get('objectId')
elements = slides[0].get('pageElements', [])
title_id = elements[0].get('objectId')
subtitle_id = elements[1].get('objectId')

requests.append({
    'insertText': {
        'objectId': title_id,
        'text': slides_data[0]['title']
    }
})
requests.append({
    'insertText': {
        'objectId': subtitle_id,
        'text': slides_data[0]['subtitle']
    }
})

# Create remaining slides
for i, slide in enumerate(slides_data[1:]):
    slide_id = f"slide_{i+1}"
    requests.append({
        'createSlide': {
            'objectId': slide_id,
            'slideLayoutReference': {
                'predefinedLayout': 'TITLE_AND_BODY'
            }
        }
    })

# First batch: create slides and insert text on slide 0
slides_service.presentations().batchUpdate(
    presentationId=presentation_id, body={'requests': requests}).execute()

# Second batch: insert texts to new slides
presentation = slides_service.presentations().get(presentationId=presentation_id).execute()
slides = presentation.get('slides', [])

text_requests = []
for i, slide_data in enumerate(slides_data[1:]):
    # Slide 0 is the title slide. Slides 1 to N are the new ones.
    slide_elements = slides[i+1].get('pageElements', [])
    for el in slide_elements:
        if 'shape' in el and 'placeholder' in el['shape']:
            ph_type = el['shape']['placeholder'].get('type')
            if ph_type == 'TITLE':
                text_requests.append({
                    'insertText': {
                        'objectId': el['objectId'],
                        'text': slide_data['title']
                    }
                })
            elif ph_type == 'BODY':
                text_requests.append({
                    'insertText': {
                        'objectId': el['objectId'],
                        'text': slide_data['content']
                    }
                })

if text_requests:
    slides_service.presentations().batchUpdate(
        presentationId=presentation_id, body={'requests': text_requests}).execute()

print("Slides content generated successfully.")

# share with anyone with the link
permission = {
    'type': 'anyone',
    'role': 'writer',
}
drive_service = build('drive', 'v3', credentials=creds)
drive_service.permissions().create(fileId=presentation_id, body=permission).execute()
print("Permission updated: Anyone with the link can edit")
