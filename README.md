# 기법별 주식 모의매매 (실험용)

실제 주문이나 계좌 연결은 없습니다. 투자 조언이 아니라 매매기법 효과를 보는 실험입니다.

- 6개 기법(미너비니 VCP, 오닐 CAN SLIM, 쿨라매기, 다바스, 눌림목, 이평선 정배열)을 기법당 1,000만원, 종목당 100만원, 10종목 유지로 모의 운용합니다.
- GitHub Actions가 평일 장중 30분마다 `paper_trader.py --mode auto`를 실행하고 결과를 이 저장소에 커밋합니다.
- 결과 파일: `기법별_모의매매_추적.xlsx` (맨 앞 '종합' 탭), 상태: `data/state.json`, 로그: `data/run_log.txt`.
- 수동 실행: Actions 탭 → paper-trade → Run workflow.
