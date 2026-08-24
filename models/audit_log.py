from datetime import datetime
from models import db


class AuditLog(db.Model):
    """수정 이력 관리 - 누가, 언제, 무엇을 변경했는지 기록"""
    __tablename__ = 'audit_log'
    id = db.Column(db.Integer, primary_key=True)
    target_type = db.Column(db.String(50), nullable=False)   # 'TestItem', 'Inspection', 'ReInspectionIssue' 등
    target_id = db.Column(db.Integer, nullable=False)         # 수정된 레코드의 ID
    action = db.Column(db.String(20), nullable=False)         # 'create', 'update', 'delete'
    field_name = db.Column(db.String(50), nullable=False)     # 변경된 필드명
    old_value = db.Column(db.Text, default='')                # 변경 전 값
    new_value = db.Column(db.Text, default='')                # 변경 후 값
    modified_by = db.Column(db.String(50), default='')        # 수정한 사람
    modified_at = db.Column(db.DateTime, default=datetime.now)

    def to_dict(self):
        return {
            'id': self.id,
            'target_type': self.target_type,
            'target_id': self.target_id,
            'action': self.action,
            'field_name': self.field_name,
            'old_value': self.old_value or '',
            'new_value': self.new_value or '',
            'modified_by': self.modified_by or '',
            'modified_at': self.modified_at.strftime('%Y-%m-%d %H:%M:%S') if self.modified_at else ''
        }


def record_audit(target_type, target_id, action, field_name, old_value, new_value, modified_by=''):
    """수정 이력 기록 헬퍼 함수"""
    # 값이 같으면 기록하지 않음
    if str(old_value or '') == str(new_value or ''):
        return
    log = AuditLog(
        target_type=target_type,
        target_id=target_id,
        action=action,
        field_name=field_name,
        old_value=str(old_value or ''),
        new_value=str(new_value or ''),
        modified_by=modified_by
    )
    db.session.add(log)
