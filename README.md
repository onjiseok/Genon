# Genon

GenOS 에이전트 워크플로우 QA 자료 저장소.

## 문서

- [AI 에이전트 평가 기준표 · 테스트 시나리오 참고자료](docs/ai-agent-evaluation-reference.md)
  — 에이전트 **품질**(정확성·안전성·일관성) 평가 기준표(rubric), 테스트 시나리오 유형,
  실패 모드 대응표, 공개 벤치마크 레퍼런스.

## 도구

- [tools/extract_json_fields.py](tools/extract_json_fields.py)
  — 평가 결과 엑셀의 JSON 셀(예: M열)에서 `skills_declared` 등 원하는 키만 뽑아 새 열로 추가.
  `python tools/extract_json_fields.py 입력.xlsx --col M --keys skills_declared,case_id`
