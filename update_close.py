"""앱을 열지 않아도 매일 기록되도록, 작업 스케줄러에 걸어두는 스크립트.

수동 실행:  python update_close.py
"""
from close_tracker import NAME, compute_averages, update_log

if __name__ == "__main__":
    log, new_rows, n_fixed, note = update_log()
    if note:
        print(note)
    print(f"[{NAME}] 새로 기록 {len(new_rows)}건 / 고친 기록 {n_fixed}건 / 전체 {len(log)}건")
    if not log.empty:
        print(compute_averages(log, "거래일").to_string(index=False))
