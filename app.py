import os
import shutil
import glob
from flask import Flask, redirect
from models import db
from models.test_item import TestItem
from models.daily_snapshot import DailySnapshot
from routes.test_status import test_status_bp, init_db_from_excel, EXCEL_PATH
from apscheduler.schedulers.background import BackgroundScheduler
from datetime import datetime, date

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SEED_EXCEL = os.path.join(BASE_DIR, 'seed_data', '26_냉장고검증파트_개발검증.xlsx')

app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///indiv_test.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB 파일 업로드 제한
app.config['SECRET_KEY'] = 'chamber_admin_secret_key_2024_secure'

# DB 초기화
db.init_app(app)

# Blueprint 등록
app.register_blueprint(test_status_bp)


@app.route('/')
def index():
    """루트 접속 시 단독시험 화면으로 이동"""
    return redirect('/test-status')


@app.after_request
def add_cors_headers(resp):
    """메인 허브(3001)가 통계 API를 호출할 수 있도록 CORS 허용"""
    resp.headers['Access-Control-Allow-Origin'] = '*'
    resp.headers['Access-Control-Allow-Methods'] = 'GET, POST, PUT, DELETE, OPTIONS'
    resp.headers['Access-Control-Allow-Headers'] = 'Content-Type'
    return resp


def bootstrap_seed_data():
    """런타임 Excel 파일이 없으면 seed_data의 초기 사본으로 생성"""
    if not os.path.exists(EXCEL_PATH) and os.path.exists(SEED_EXCEL):
        shutil.copy2(SEED_EXCEL, EXCEL_PATH)
        print(f'[초기화] seed_data에서 Excel 복사: {EXCEL_PATH}')


def save_daily_snapshot():
    """현재 TestItem 데이터를 오늘 날짜 스냅샷으로 저장"""
    today_str = date.today().strftime('%Y-%m-%d')
    # 오늘 스냅샷이 이미 있으면 삭제 후 다시 저장 (최신 상태 유지)
    DailySnapshot.query.filter_by(snapshot_date=today_str).delete()
    db.session.commit()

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
    print(f'[{datetime.now()}] 📸 스냅샷 저장 완료: {today_str} ({len(items)}건)')


def daily_sync_job():
    """매일 자정 자동 동기화 - 당일 진행 사항 기준으로 상태 재평가"""
    with app.app_context():
        print(f'[{datetime.now()}] 🔄 자동 동기화 시작...')
        try:
            # ★ 삭제 전에 오늘 날짜 스냅샷 저장!
            save_daily_snapshot()

            TestItem.query.delete()
            db.session.commit()
            init_db_from_excel()
            print(f'[{datetime.now()}] ✅ 자동 동기화 완료')
        except Exception as e:
            print(f'[{datetime.now()}] ❌ 자동 동기화 실패: {e}')


def backup_database():
    """DB 파일을 backups 폴더에 백업 (최대 30개 유지)"""
    try:
        instance_dir = os.path.join(BASE_DIR, 'instance')
        backup_dir = os.path.join(instance_dir, 'backups')
        os.makedirs(backup_dir, exist_ok=True)

        db_path = os.path.join(instance_dir, 'indiv_test.db')
        if not os.path.exists(db_path):
            return

        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        backup_path = os.path.join(backup_dir, f'indiv_test_{timestamp}.db')

        shutil.copy2(db_path, backup_path)
        wal_path = db_path + '-wal'
        if os.path.exists(wal_path):
            shutil.copy2(wal_path, backup_path + '-wal')
        shm_path = db_path + '-shm'
        if os.path.exists(shm_path):
            shutil.copy2(shm_path, backup_path + '-shm')

        backups = sorted(glob.glob(os.path.join(backup_dir, 'indiv_test_*.db')),
                        key=os.path.getmtime)
        if len(backups) > 30:
            for old_backup in backups[:-30]:
                os.remove(old_backup)
                for ext in ['-wal', '-shm']:
                    old_ext = old_backup + ext
                    if os.path.exists(old_ext):
                        os.remove(old_ext)

        print(f'[{datetime.now()}] 💾 DB 백업 완료: {backup_path}')
    except Exception as e:
        print(f'[{datetime.now()}] ❌ DB 백업 실패: {e}')


def migrate_db():
    """DB 마이그레이션 - 새로운 컬럼/테이블 자동 추가"""
    # test_item 테이블에 modified_by 컬럼 추가
    try:
        result = db.session.execute(db.text("PRAGMA table_info(test_item)"))
        columns = [row[1] for row in result]
        if 'modified_by' not in columns:
            db.session.execute(db.text("ALTER TABLE test_item ADD COLUMN modified_by VARCHAR(50) DEFAULT ''"))
            db.session.commit()
            print('[마이그레이션] test_item.modified_by 컬럼 추가 완료')
    except Exception as e:
        print(f'[마이그레이션] 스킵: {e}')


bootstrap_seed_data()

with app.app_context():
    db.create_all()
    migrate_db()
    if os.path.exists(EXCEL_PATH):
        init_db_from_excel()
        # 최초 실행 시 오늘 스냅샷 저장
        save_daily_snapshot()
    else:
        print(f'⚠️ Excel 파일이 없습니다: {EXCEL_PATH}')
        print('   운영 Excel(26_냉장고검증파트_개발검증.xlsx)을 저장소 루트에 복사한 뒤 서버를 다시 시작하세요.')
    # 최초 실행 시 DB 백업
    backup_database()

# 스케줄러 설정
scheduler = BackgroundScheduler(timezone='Asia/Seoul')
# 매일 자정(00:00) 자동 동기화
scheduler.add_job(daily_sync_job, 'cron', hour=0, minute=0, id='daily_sync')
# 1시간마다 DB 백업
scheduler.add_job(backup_database, 'interval', hours=1, id='hourly_backup')
scheduler.start()

if __name__ == '__main__':
    app.run(debug=True, host='0.0.0.0', port=3003)
