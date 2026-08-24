from flask import Blueprint, render_template, jsonify, request, make_response
from datetime import datetime, date, timedelta
from sqlalchemy import func
import io
import csv
import openpyxl
import os

from models import db
from models.test_item import TestItem
from models.daily_snapshot import DailySnapshot
from models.audit_log import AuditLog, record_audit

test_status_bp = Blueprint('test_status', __name__)

EXCEL_PATH = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), '26_냉장고검증파트_개발검증.xlsx')
SHEET_NAME = '개인챔버 현황'
TURNKEY_SHEET_NAME = 'Turnkey 시험이력'

# 엑셀 파일 수정시각 캐시
_excel_mtime = None
_excel_data_cache = None
_turnkey_data_cache = None
_turnkey_mtime = None


def _get_excel_mtime():
    """엑셀 파일 수정시각 확인"""
    try:
        return os.path.getmtime(EXCEL_PATH)
    except Exception:
        return None


def read_excel_data():
    """엑셀 파일에서 개인챔버 현황 데이터 읽기 - 동적 구조 파싱"""
    global _excel_mtime, _excel_data_cache
    
    # 파일 수정시각 확인하여 캐시 사용
    current_mtime = _get_excel_mtime()
    if _excel_data_cache and current_mtime and current_mtime == _excel_mtime:
        return _excel_data_cache
    
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    except Exception:
        import shutil
        temp_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'temp_copy.xlsx')
        if not os.path.exists(temp_path):
            shutil.copy2(EXCEL_PATH, temp_path)
        wb = openpyxl.load_workbook(temp_path, data_only=True, read_only=True)
    
    # '개인챔버 현황' 시트 우선, 없으면 첫 번째 시트
    if SHEET_NAME in wb.sheetnames:
        ws = wb[SHEET_NAME]
    else:
        ws = wb[wb.sheetnames[0]]
    
    # 시트 최대 컬럼 수 저장 (close 전에 저장)
    max_col = ws.max_column
    
    # 모든 행을 리스트로 읽기
    rows = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=False):
        row_data = {}
        for cell in row:
            if cell.value is not None:
                val = cell.value
                if isinstance(val, datetime):
                    val = val.strftime('%Y-%m-%d')
                row_data[cell.column] = val
        rows.append(row_data)
    
    wb.close()
    
    # 임시 파일 정리 (원본 파일이 정상이면 temp_copy.xlsx 삭제)
    temp_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'temp_copy.xlsx')
    if os.path.exists(temp_path):
        try:
            os.remove(temp_path)
        except Exception:
            pass
    
    result = {
        'date': '',
        'title': '',
        'running_chambers': 0,
        'headers': {},
        'date_columns': [],
        'tests': []
    }
    
    # "시험명"이 포함된 행을 헤더로 찾기
    header_row_idx = None
    for i, row in enumerate(rows):
        for col, val in row.items():
            if isinstance(val, str) and '시험명' in val:
                header_row_idx = i
                break
        if header_row_idx is not None:
            break
    
    if header_row_idx is None:
        # 헤더를 찾지 못하면 빈 결과 반환
        _excel_data_cache = result
        _excel_mtime = current_mtime
        return result
    
    # 헤더 이전 행에서 날짜, 제목, 진행챔버 수 추출
    for i in range(header_row_idx - 1, -1, -1):
        row = rows[i]
        if not result['running_chambers'] and row.get(2, ''):
            val2 = str(row.get(2, ''))
            if '진행챔버' in val2 or '진행 챔버' in val2:
                result['running_chambers'] = row.get(3, 0)
        if not result['title'] and row.get(2, ''):
            val2 = str(row.get(2, ''))
            if '시험 현황' in val2 or '시험현황' in val2:
                result['title'] = val2
        if not result['date'] and row.get(2, ''):
            val2 = str(row.get(2, ''))
            # 날짜 형식인지 확인
            if '-' in val2 and len(val2) >= 8:
                result['date'] = val2
    
    # 헤더 행 파싱 - 헤더 이름으로 동적 컬럼 매핑
    header_row = rows[header_row_idx]
    
    # 헤더 이름 → 컬럼 번호 매핑
    col_map = {}
    for col_num, val in header_row.items():
        if val:
            col_map[str(val).strip()] = col_num
    
    # 키워드로 컬럼 찾기
    def find_col(keywords):
        for kw in keywords:
            for name, col in col_map.items():
                if kw in name:
                    return col
        return None
    
    col_test_name = find_col(['시험명'])
    col_product_group = find_col(['제품군'])
    col_pjt = find_col(['PJT', 'pjt'])
    col_chamber = find_col(['챔버'])
    col_manager = find_col(['담당자'])
    col_start_date = find_col(['시작일', '시작'])
    col_expected_end = find_col(['예상', '종료', '완료예정'])
    col_progress = find_col(['진행율', '진행률'])
    col_model = find_col(['Model', 'model', '모델'])
    col_change_point = find_col(['변경점', '변경'])
    
    result['headers'] = {
        'test_name': header_row.get(col_test_name, '시험명') if col_test_name else '시험명',
        'product_group': header_row.get(col_product_group, '제품군') if col_product_group else '제품군',
        'pjt': header_row.get(col_pjt, 'PJT') if col_pjt else 'PJT',
        'chamber': header_row.get(col_chamber, '챔버') if col_chamber else '챔버',
        'manager': header_row.get(col_manager, '담당자') if col_manager else '담당자',
        'start_date': header_row.get(col_start_date, '시작일') if col_start_date else '시작일',
        'expected_end': header_row.get(col_expected_end, '예상 종료 일정') if col_expected_end else '예상 종료 일정',
        'progress': header_row.get(col_progress, '진행율') if col_progress else '진행율',
        'model': header_row.get(col_model, 'Model') if col_model else 'Model',
        'change_point': header_row.get(col_change_point, '변경점') if col_change_point else '변경점'
    }
    
    # 날짜 컬럼 시작 위치: 변경점 다음 컬럼부터
    date_start_col = (col_change_point or col_model or col_expected_end or 7) + 1
    
    # 날짜 컬럼 동적 감지
    date_cols = []
    col = date_start_col
    while col <= max_col:  # 시트 전체 컬럼까지 검색
        date_val = header_row.get(col, '')
        check_val = header_row.get(col + 1, '')
        if date_val:
            date_cols.append({
                'date': date_val,
                'date_col': col,
                'check_col': col + 1
            })
            col += 2
        else:
            break
    result['date_columns'] = date_cols
    
    # 데이터 행 파싱 (헤더 다음 행부터)
    for i in range(header_row_idx + 1, len(rows)):
        row = rows[i]
        # 시험명이 비어있으면 스킵
        if not row.get(col_test_name):
            continue
        
        # 진행율 파싱
        progress_val = 0
        if col_progress:
            raw_progress = row.get(col_progress, 0)
            if isinstance(raw_progress, (int, float)):
                progress_val = int(raw_progress * 100) if raw_progress <= 1 else int(raw_progress)
            elif isinstance(raw_progress, str) and raw_progress.strip():
                try:
                    p = float(raw_progress.replace('%', '').strip())
                    progress_val = int(p) if p > 1 else int(p * 100)
                except ValueError:
                    pass
        
        test = {
            'test_name': row.get(col_test_name, ''),
            'product_group': row.get(col_product_group, ''),
            'pjt': row.get(col_pjt, ''),
            'chamber': row.get(col_chamber, ''),
            'manager': row.get(col_manager, ''),
            'start_date': row.get(col_start_date, ''),
            'expected_end': row.get(col_expected_end, ''),
            'progress': progress_val,
            'model': row.get(col_model, ''),
            'change_point': row.get(col_change_point, ''),
            'daily': []
        }
        for dc in result['date_columns']:
            daily_item = {
                'date': dc['date'],
                'case_content': row.get(dc['date_col'], ''),
                'check_content': row.get(dc['check_col'], '')
            }
            test['daily'].append(daily_item)
        result['tests'].append(test)
    
    # 캐시 업데이트
    _excel_data_cache = result
    _excel_mtime = current_mtime
    
    return result


def init_db_from_excel():
    """엑셀 데이터를 DB로 초기화 - 당일 진행 사항 기준"""
    if TestItem.query.count() > 0:
        return
    
    today_str = date.today().strftime('%Y-%m-%d')
    data = read_excel_data()
    for test in data['tests']:
        status = '시험중'
        progress_note = ''
        
        # 당일 진행 사항 찾기
        today_content = ''
        today_check = ''
        for daily in test['daily']:
            daily_date = str(daily.get('date', ''))
            if daily_date == today_str:
                today_content = daily.get('case_content', '')
                today_check = daily.get('check_content', '')
                break
        
        if today_content:
            content = today_content.strip()
            if '시험종료' in content or '성적서 작성' in content:
                status = '완료'
            elif '대기' in content or '시험대기' in content:
                status = '예정'
            else:
                status = '시험중'
            progress_note = content
        elif today_check:
            progress_note = today_check.strip()
            status = '시험중'
        else:
            # 오늘 날짜 컬럼에 내용이 없으면 시험중
            status = '시험중'
            # 가장 최근 과거 내용을 참고용으로 표시
            for daily in reversed(test['daily']):
                if daily.get('case_content'):
                    progress_note = daily['case_content'].strip()
                    break
        
        item = TestItem(
            test_name=test['test_name'],
            product_group=test['product_group'],
            pjt=test['pjt'],
            chamber=test['chamber'],
            manager=test['manager'],
            start_date=test.get('start_date', ''),
            expected_end=test['expected_end'],
            model=test['model'],
            change_point=test['change_point'],
            status=status,
            progress_note=progress_note,
            progress=test.get('progress', 0)
        )
        db.session.add(item)
    db.session.commit()


# ===== 페이지 라우트 =====

@test_status_bp.route('/test-status')
def test_status_page():
    """시험현황 페이지"""
    return render_template('test_status.html')


# ===== API 라우트 =====

@test_status_bp.route('/api/test-status/data')
def get_data():
    """엑셀 원본 데이터 API"""
    try:
        data = read_excel_data()
        return jsonify(data)
    except Exception as e:
        return jsonify({'error': str(e)}), 500


@test_status_bp.route('/api/test-status/items', methods=['GET'])
def get_items():
    """시험 항목 목록 조회 - 날짜 파라미터 및 페이지네이션 지원"""
    query_date = request.args.get('date', '')
    page = request.args.get('page', 1, type=int)
    per_page = 50  # 한 번에 50개씩 조회
    today_str = date.today().strftime('%Y-%m-%d')

    if query_date and query_date != today_str:
        # 과거 날짜 → 스냅샷에서 조회
        snapshots = DailySnapshot.query.filter_by(snapshot_date=query_date).order_by(DailySnapshot.id).all()
        if not snapshots:
            return jsonify({'is_historical': True, 'has_data': False, 'items': [], 'message': f'{query_date} 데이터가 없습니다.'})
        return jsonify({
            'is_historical': True,
            'has_data': True,
            'items': [{
                'id': s.id,
                'test_name': s.test_name,
                'product_group': s.product_group,
                'pjt': s.pjt,
                'chamber': s.chamber,
                'manager': s.manager,
                'start_date': s.start_date,
                'expected_end': s.expected_end,
                'model': s.model,
                'change_point': s.change_point,
                'status': s.status,
                'progress_note': s.progress_note,
                'progress': s.progress
            } for s in snapshots]
        })
    else:
        # 오늘 → 현재 DB에서 조회 (페이지네이션)
        pagination = TestItem.query.order_by(TestItem.id).paginate(page=page, per_page=per_page, error_out=False)
        items = pagination.items
        return jsonify({
            'is_historical': False,
            'has_data': True,
            'items': [{
                'id': item.id,
                'test_name': item.test_name,
                'product_group': item.product_group,
                'pjt': item.pjt,
                'chamber': item.chamber,
                'manager': item.manager,
                'start_date': item.start_date,
                'expected_end': item.expected_end,
                'model': item.model,
                'change_point': item.change_point,
                'status': item.status,
                'progress_note': item.progress_note,
                'progress': item.progress
            } for item in items],
            'total': pagination.total,
            'pages': pagination.pages,
            'current_page': page
        })


@test_status_bp.route('/api/test-status/items', methods=['POST'])
def add_item():
    """시험 항목 추가"""
    data = request.json
    modified_by = data.get('modified_by', '')
    item = TestItem(
        test_name=data.get('test_name', ''),
        product_group=data.get('product_group', ''),
        pjt=data.get('pjt', ''),
        chamber=data.get('chamber', ''),
        manager=data.get('manager', ''),
        expected_end=data.get('expected_end', ''),
        model=data.get('model', ''),
        change_point=data.get('change_point', ''),
        status=data.get('status', '시험중'),
        progress_note=data.get('progress_note', ''),
        modified_by=modified_by
    )
    db.session.add(item)
    db.session.commit()
    
    # 수정 이력 기록
    field_labels = {
        'test_name': '시험명', 'product_group': '제품군', 'pjt': 'PJT',
        'chamber': '챔버', 'manager': '담당자', 'expected_end': '예상종료일정',
        'model': 'Model', 'change_point': '변경점', 'status': '상태',
        'progress_note': '진행사항', 'progress': '진행율'
    }
    for field, label in field_labels.items():
        val = data.get(field, '')
        if val:
            record_audit('TestItem', item.id, 'create', label, '', val, modified_by)
    db.session.commit()
    
    return jsonify({'success': True, 'id': item.id})


@test_status_bp.route('/api/test-status/items/<int:item_id>', methods=['PUT'])
def update_item(item_id):
    """시험 항목 수정"""
    item = TestItem.query.get_or_404(item_id)
    data = request.json
    modified_by = data.get('modified_by', '')
    
    # 수정 이력 기록을 위해 변경 전 값 저장
    field_map = {
        'test_name': ('시험명', item.test_name),
        'product_group': ('제품군', item.product_group),
        'pjt': ('PJT', item.pjt),
        'chamber': ('챔버', item.chamber),
        'manager': ('담당자', item.manager),
        'start_date': ('시작일', item.start_date),
        'expected_end': ('예상종료일정', item.expected_end),
        'model': ('Model', item.model),
        'change_point': ('변경점', item.change_point),
        'status': ('상태', item.status),
        'progress_note': ('진행사항', item.progress_note),
        'progress': ('진행율', item.progress),
    }
    
    # 변경된 필드에 대해 audit log 기록
    for field, (label, old_val) in field_map.items():
        if field in data:
            new_val = data[field]
            if field == 'progress' and new_val is not None:
                new_val = int(new_val)
            record_audit('TestItem', item_id, 'update', label, old_val, new_val, modified_by)
    
    item.test_name = data.get('test_name', item.test_name)
    item.product_group = data.get('product_group', item.product_group)
    item.pjt = data.get('pjt', item.pjt)
    item.chamber = data.get('chamber', item.chamber)
    item.manager = data.get('manager', item.manager)
    item.start_date = data.get('start_date', item.start_date)
    item.expected_end = data.get('expected_end', item.expected_end)
    item.model = data.get('model', item.model)
    item.change_point = data.get('change_point', item.change_point)
    item.status = data.get('status', item.status)
    item.progress_note = data.get('progress_note', item.progress_note)
    if 'progress' in data:
        item.progress = int(data['progress']) if data['progress'] is not None else 0
    item.updated_at = datetime.now()
    item.modified_by = modified_by
    
    db.session.commit()
    
    # ★ 오늘 날짜 스냅샷도 함께 업데이트 (수정 내용 보존)
    today_str = date.today().strftime('%Y-%m-%d')
    snapshot = DailySnapshot.query.filter_by(
        snapshot_date=today_str,
        test_name=item.test_name,
        chamber=item.chamber
    ).first()
    if snapshot:
        snapshot.status = item.status
        snapshot.progress_note = item.progress_note
        snapshot.progress = item.progress
        snapshot.product_group = item.product_group
        snapshot.pjt = item.pjt
        snapshot.manager = item.manager
        snapshot.expected_end = item.expected_end
        snapshot.model = item.model
        snapshot.change_point = item.change_point
    else:
        snapshot = DailySnapshot(
            snapshot_date=today_str,
            test_name=item.test_name,
            product_group=item.product_group,
            pjt=item.pjt,
            chamber=item.chamber,
            manager=item.manager,
            expected_end=item.expected_end,
            model=item.model,
            change_point=item.change_point,
            status=item.status,
            progress_note=item.progress_note,
            progress=item.progress
        )
        db.session.add(snapshot)
    db.session.commit()
    
    return jsonify({'success': True})


@test_status_bp.route('/api/test-status/items/<int:item_id>', methods=['DELETE'])
def delete_item(item_id):
    """시험 항목 삭제"""
    item = TestItem.query.get_or_404(item_id)
    db.session.delete(item)
    db.session.commit()
    return jsonify({'success': True})


@test_status_bp.route('/api/test-status/stats')
def get_stats():
    """통계 데이터 - 날짜 파라미터 지원"""
    query_date = request.args.get('date', '')
    today_str = date.today().strftime('%Y-%m-%d')
    
    if query_date and query_date != today_str:
        # 과거 날짜 → 스냅샷에서 통계
        snapshots = DailySnapshot.query.filter_by(snapshot_date=query_date).all()
        total = len(snapshots)
        scheduled = sum(1 for s in snapshots if s.status == '예정')
        testing = sum(1 for s in snapshots if s.status == '시험중')
        completed = sum(1 for s in snapshots if s.status == '완료')
        delayed = sum(1 for s in snapshots if s.status == '지연')
        overdue = sum(1 for s in snapshots if s.expected_end and s.expected_end < query_date and s.status != '완료')
        return jsonify({
            'total': total, 'scheduled': scheduled, 'testing': testing,
            'completed': completed, 'delayed': delayed, 'overdue': overdue
        })
    
    total = TestItem.query.count()
    scheduled = TestItem.query.filter_by(status='예정').count()
    testing = TestItem.query.filter_by(status='시험중').count()
    completed = TestItem.query.filter_by(status='완료').count()
    delayed = TestItem.query.filter_by(status='지연').count()
    
    today = date.today().strftime('%Y-%m-%d')
    overdue_items = TestItem.query.filter(
        TestItem.expected_end != '',
        TestItem.expected_end < today,
        TestItem.status != '완료'
    ).all()
    overdue_count = len(overdue_items)
    
    return jsonify({
        'total': total,
        'scheduled': scheduled,
        'testing': testing,
        'completed': completed,
        'delayed': delayed,
        'overdue': overdue_count
    })


@test_status_bp.route('/api/test-status/available-dates')
def get_available_dates():
    """스냅샷이 있는 날짜 목록 조회"""
    dates = db.session.query(DailySnapshot.snapshot_date).distinct().order_by(DailySnapshot.snapshot_date.desc()).all()
    return jsonify({'dates': [d[0] for d in dates]})


# 월별 차트 캐시
_monthly_chart_cache = None
_monthly_chart_mtime = None

# 담당자별 챔버 차트 캐시
_manager_chart_cache = None
_manager_chart_cache_time = None
_MANAGER_CHART_CACHE_DURATION = 300  # 5분

@test_status_bp.route('/api/test-status/chart/monthly')
def get_monthly_chart():
    """월별 시험 추이 데이터 - Turnkey 시험이력 시트 기준 (캐시 적용)"""
    global _monthly_chart_cache, _monthly_chart_mtime
    
    current_mtime = _get_excel_mtime()
    if _monthly_chart_cache and current_mtime and current_mtime == _monthly_chart_mtime:
        return jsonify(_monthly_chart_cache)
    
    try:
        wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    except Exception:
        import shutil
        temp_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'temp_copy.xlsx')
        if not os.path.exists(temp_path):
            shutil.copy2(EXCEL_PATH, temp_path)
        wb = openpyxl.load_workbook(temp_path, data_only=True, read_only=True)
    
    if 'Turnkey 시험이력' not in wb.sheetnames:
        wb.close()
        result = {'labels': [], 'total': [], 'pass': [], 'ng': []}
        _monthly_chart_cache = result
        _monthly_chart_mtime = current_mtime
        return jsonify(result)
    
    ws = wb['Turnkey 시험이력']
    
    # 월별 데이터 집계 (Col 22=월, Col 23=년도, Col 20=결과)
    monthly_data = {}  # key: 'YYYY/MM', value: {'total': N, 'pass': N, 'ng': N}
    
    for row_idx in range(11, ws.max_row + 1):
        month_val = ws.cell(row=row_idx, column=22).value
        year_val = ws.cell(row=row_idx, column=23).value
        result_val = ws.cell(row=row_idx, column=20).value
        
        if not month_val or not year_val:
            continue
        
        try:
            year_int = int(year_val)
            month_int = int(month_val)
        except (ValueError, TypeError):
            continue
        
        key = f'{year_int}/{month_int:02d}'
        
        if key not in monthly_data:
            monthly_data[key] = {'total': 0, 'pass': 0, 'ng': 0}
        
        monthly_data[key]['total'] += 1
        
        if result_val and str(result_val).strip().upper() == 'PASS':
            monthly_data[key]['pass'] += 1
        elif result_val and str(result_val).strip().upper() in ('NG', 'FAIL'):
            monthly_data[key]['ng'] += 1
    
    wb.close()
    
    # 시간순 정렬
    sorted_keys = sorted(monthly_data.keys())
    
    labels = []
    total_data = []
    pass_data = []
    ng_data = []
    
    for key in sorted_keys:
        # 라벨은 'M월' 형식 (연도가 바뀌면 'YY년 M월')
        parts = key.split('/')
        year_short = parts[0][-2:]
        month_num = int(parts[1])
        label = f'{year_short} {month_num}월'
        
        labels.append(label)
        total_data.append(monthly_data[key]['total'])
        pass_data.append(monthly_data[key]['pass'])
        ng_data.append(monthly_data[key]['ng'])
    
    result = {
        'labels': labels,
        'total': total_data,
        'pass': pass_data,
        'ng': ng_data
    }
    _monthly_chart_cache = result
    _monthly_chart_mtime = current_mtime
    
    return jsonify(result)


@test_status_bp.route('/api/test-status/chart/manager')
def get_manager_chart():
    """담당자별 챔버 현황 (캐시 적용)"""
    global _manager_chart_cache, _manager_chart_cache_time

    # 캐시 확인
    current_time = datetime.now()
    if _manager_chart_cache and _manager_chart_cache_time:
        elapsed = (current_time - _manager_chart_cache_time).total_seconds()
        if elapsed < _MANAGER_CHART_CACHE_DURATION:
            return jsonify(_manager_chart_cache)

    # 데이터베이스에서 조회
    results = db.session.query(
        TestItem.manager,
        func.count(TestItem.id).label('count')
    ).group_by(TestItem.manager).all()

    labels = []
    data = []
    for r in results:
        if r.manager:
            labels.append(r.manager)
            data.append(r.count)

    result = {'labels': labels, 'data': data}

    # 캐시 저장
    _manager_chart_cache = result
    _manager_chart_cache_time = current_time

    return jsonify(result)


@test_status_bp.route('/api/test-status/export/csv')
def export_csv():
    """CSV 내보내기"""
    items = TestItem.query.order_by(TestItem.id).all()
    
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['No.', '시험명', '제품군', 'PJT', '챔버', '담당자', '예상종료일정', 'Model', '변경점', '상태', '진행율', '진행사항'])
    
    for item in items:
        writer.writerow([
            item.id,
            item.test_name,
            item.product_group,
            item.pjt,
            item.chamber,
            item.manager,
            item.expected_end,
            item.model,
            item.change_point,
            item.status,
            f"{item.progress}%",
            item.progress_note or ''
        ])
    
    output.seek(0)
    response = make_response(output.getvalue())
    response.headers['Content-Type'] = 'text/csv; charset=utf-8-sig'
    response.headers['Content-Disposition'] = f'attachment; filename=test_status_{date.today()}.csv'
    return response


@test_status_bp.route('/api/test-status/sync', methods=['POST'])
def sync_from_excel():
    """엑셀 데이터로 DB 동기화"""
    global _excel_mtime, _excel_data_cache, _manager_chart_cache, _manager_chart_cache_time
    # 캐시 무효화
    _excel_mtime = None
    _excel_data_cache = None
    _manager_chart_cache = None
    _manager_chart_cache_time = None
    
    # ★ 동기화 전에 오늘 스냅샷 저장
    today_str = date.today().strftime('%Y-%m-%d')
    existing_snapshots = DailySnapshot.query.filter_by(snapshot_date=today_str).count()
    if existing_snapshots == 0:
        items = TestItem.query.all()
        for item in items:
            snapshot = DailySnapshot(
                snapshot_date=today_str,
                test_name=item.test_name,
                product_group=item.product_group,
                pjt=item.pjt,
                chamber=item.chamber,
                manager=item.manager,
                expected_end=item.expected_end,
                model=item.model,
                change_point=item.change_point,
                status=item.status,
                progress_note=item.progress_note,
                progress=item.progress
            )
            db.session.add(snapshot)
        db.session.commit()
    
    TestItem.query.delete()
    db.session.commit()
    init_db_from_excel()
    return jsonify({'success': True, 'message': '엑셀 데이터 동기화 완료'})


@test_status_bp.route('/api/test-status/upload-excel', methods=['POST'])
def upload_excel():
    """Excel 파일 업로드 후 DB 동기화 (1클릭 PLM 연동)"""
    global _excel_mtime, _excel_data_cache
    
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': '파일이 선택되지 않았습니다.'}), 400
    
    file = request.files['file']
    if not file.filename.endswith(('.xlsx', '.xls')):
        return jsonify({'success': False, 'message': 'Excel 파일(.xlsx)만 업로드 가능합니다.'}), 400
    
    try:
        import shutil
        # 기존 Excel 파일 백업
        backup_path = EXCEL_PATH + '.backup'
        if os.path.exists(EXCEL_PATH):
            shutil.copy2(EXCEL_PATH, backup_path)
        
        # 업로드된 파일 저장
        file.save(EXCEL_PATH)
        
        # 캐시 무효화 및 DB 동기화
        _excel_mtime = None
        _excel_data_cache = None
        
        TestItem.query.delete()
        db.session.commit()
        init_db_from_excel()
        
        return jsonify({'success': True, 'message': '☁️ Excel 업로드 동기화 완료!'})
        
    except Exception as e:
        # 실패 시 백업 복원
        if os.path.exists(backup_path):
            shutil.copy2(backup_path, EXCEL_PATH)
        return jsonify({'success': False, 'message': f'동기화 실패: {str(e)}'}), 500


@test_status_bp.route('/api/test-status/excel-updated')
def check_excel_updated():
    """엑셀 파일 변경 여부 확인"""
    global _excel_mtime
    current_mtime = _get_excel_mtime()
    changed = current_mtime != _excel_mtime if _excel_mtime else True
    return jsonify({
        'changed': changed,
        'last_known_mtime': _excel_mtime,
        'current_mtime': current_mtime
    })


@test_status_bp.route('/api/test-status/audit-log/<int:item_id>')
def get_audit_log(item_id):
    """특정 시험 항목의 수정 이력 조회"""
    logs = AuditLog.query.filter_by(target_type='TestItem', target_id=item_id).order_by(AuditLog.modified_at.desc()).all()
    return jsonify({
        'item_id': item_id,
        'logs': [log.to_dict() for log in logs]
    })


@test_status_bp.route('/api/test-status/audit-log')
def get_all_audit_logs():
    """전체 수정 이력 조회 (최근 100건)"""
    target_type = request.args.get('target_type', '')
    query = AuditLog.query
    if target_type:
        query = query.filter_by(target_type=target_type)
    logs = query.order_by(AuditLog.modified_at.desc()).limit(100).all()
    return jsonify({'logs': [log.to_dict() for log in logs]})


def read_turnkey_data():
    """Turnkey 시험이력 데이터 읽기"""
    global _turnkey_mtime, _turnkey_data_cache

    # 파일 수정시각 확인하여 캐시 사용
    current_mtime = _get_excel_mtime()
    if _turnkey_data_cache and current_mtime and current_mtime == _turnkey_mtime:
        return _turnkey_data_cache

    try:
        wb = openpyxl.load_workbook(EXCEL_PATH, data_only=True, read_only=True)
    except Exception:
        import shutil
        temp_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'temp_copy.xlsx')
        if not os.path.exists(temp_path):
            shutil.copy2(EXCEL_PATH, temp_path)
        wb = openpyxl.load_workbook(temp_path, data_only=True, read_only=True)

    # Turnkey 시험이력 시트 확인
    if TURNKEY_SHEET_NAME not in wb.sheetnames:
        wb.close()
        _turnkey_data_cache = {'headers': [], 'rows': []}
        _turnkey_mtime = current_mtime
        return _turnkey_data_cache

    ws = wb[TURNKEY_SHEET_NAME]

    result = {
        'headers': [],
        'rows': []
    }

    # 헤더 읽기 (10행) - B열(2)부터 X열(24)까지, 지연유형(18), 문제점(19) 제외
    exclude_cols = {18, 19}  # 지연유형, 문제점 열 제외
    for col_idx in range(2, 25):  # B열(2)부터 X열(24)까지
        if col_idx in exclude_cols:
            continue
        cell = ws.cell(10, col_idx)  # 10행을 헤더로
        name = str(cell.value) if cell.value else f"Col{col_idx}"
        result['headers'].append({'col': col_idx, 'name': name})

    # 데이터 행 읽기 (11행부터 214행까지)
    for row_idx, row in enumerate(ws.iter_rows(min_row=11, max_row=214, values_only=False), 1):
        row_data = {}
        has_data = False
        for col_idx, cell in enumerate(row, 1):
            if 2 <= col_idx <= 24:  # B열(2)부터 X열(24)까지만
                if cell.value is not None:
                    val = cell.value
                    if isinstance(val, datetime):
                        # 날짜를 M/D 형식으로 변환 (년도 제거)
                        val = f'{val.month}/{val.day}'
                    row_data[col_idx] = val
                    has_data = True
        if has_data:
            result['rows'].append(row_data)

    # 데이터를 역순으로 정렬 (엑셀 맨 아래가 맨 위로)
    result['rows'].reverse()

    wb.close()

    # 임시 파일 정리
    temp_path = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))), 'temp_copy.xlsx')
    if os.path.exists(temp_path):
        try:
            os.remove(temp_path)
        except Exception:
            pass

    _turnkey_data_cache = result
    _turnkey_mtime = current_mtime
    return result


@test_status_bp.route('/api/test-status/turnkey-history')
def get_turnkey_history():
    """Turnkey 시험이력 데이터 조회"""
    data = read_turnkey_data()
    return jsonify(data)
