# PDF 거래명세서를 엑셀로 정리하기

Python 3.10 이상에서 실행합니다. 한 PDF에 한 건씩, 각 항목이 별도 줄에 있는 텍스트 PDF용입니다.

    python -m pip install -r requirements.txt
    python invoices.py 입력폴더 결과.xlsx --lang ko

한국어와 영어 문서를 함께 읽을 수 있습니다. 기본 출력은 영어이며 한국어를 선택하면 요약, 거래명세서, 중복, 확인 필요 시트를 만듭니다. 거래처와 문서번호가 같으면 파일명 순으로 첫 건을 남깁니다. 같은 이름의 결과 파일은 교체됩니다.

지원하는 입력 예시

    거래처: 한빛문구
    문서번호: A-101
    발행일: 2026.11.02
    합계금액: 132,000원

KRW, ₩, 원 표기를 인식합니다. 스캔 이미지나 표 안에 여러 품목이 섞인 문서는 정확한 추출을 보장하기 어려우므로 원본과 대조하세요.

가상의 한글 PDF 두 장을 생성해 실행하려면 다음을 사용하세요. reportlab은 예시 생성에만 필요합니다.

    python -m pip install reportlab
    python sample_ko.py
    python invoices.py samples_ko demo_ko.xlsx --lang ko
