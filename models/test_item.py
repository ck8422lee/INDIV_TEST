from datetime import datetime
from models import db


class TestItem(db.Model):
    __tablename__ = 'test_item'
    id = db.Column(db.Integer, primary_key=True)
    test_name = db.Column(db.String(100))      # 시험명
    product_group = db.Column(db.String(20))    # 제품군
    pjt = db.Column(db.String(20))              # PJT
    chamber = db.Column(db.String(10))          # 챔버
    manager = db.Column(db.String(20))          # 담당자
    start_date = db.Column(db.String(20))        # 시작일
    expected_end = db.Column(db.String(20))     # 예상 종료 일정
    model = db.Column(db.String(50))            # Model
    change_point = db.Column(db.String(200))    # 변경점
    status = db.Column(db.String(20), default='시험중')  # 상태 (예정/시험중/지연/완료)
    progress_note = db.Column(db.String(200), default='')  # 진행사항
    progress = db.Column(db.Integer, default=0)  # 진행율 (%)
    modified_by = db.Column(db.String(50), default='')  # 최근 수정자
    created_at = db.Column(db.DateTime, default=datetime.now)
    updated_at = db.Column(db.DateTime, default=datetime.now, onupdate=datetime.now)
