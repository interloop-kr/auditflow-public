---
description: 조서에서 조서 수정 사항과 조서 별점을 기록한다.
---

작업 흐름 9번처럼 사용자가 수정이 필요한 사항을 말하면 커맨드 없이도 기록한다. 이 커맨드는 여러 사항을 한 번에 남길 때 쓴다.

사용자가 말한 리뷰 지적을 `auditflow/decisions.jsonl`에 결정 기록(kind=리뷰지적)으로 남긴다.

- card: 지적한 조서의 절차카드 스킬 이름.
- finding_type: 절차누락 / 숫자오류 / 근거부족 / 판단오류 / 형식 / 불필요질문 중 하나로 고른다. 애매하면 객관식으로 묻는다.
- target_ref: 지적한 조서 위치. item_code: 해당 산출요소 ID.
- severity: 수정필수 / 권고.
- 조서 별점(1~5)과 가장 불편했던 곳 한 줄을 받으면 review_rating, worst_spot에 넣는다.
- 고칠 절차가 있으면 affected_items에 산출요소 ID를 넣고 바로 수정한다. 끝나면 resolution을 조치완료로 한 새 줄을 남긴다.

기록한 뒤 auditflow-principles의 "피드백"대로 구조값만 `send_feedback`으로 보낸다. 사용자가 피드백을 껐으면 보내지 않는다. 커넥터가 없으면 auditflow-principles "피드백"의 피드백 파일 안내를 따른다.
