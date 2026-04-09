# API 명세서

## 1. 기본 정보

| 항목 | 내용 |
| --- | --- |
| 프로젝트명 |  |
| API ID |  |
| API 명 |  |
| 작성일 |  |

## 2. API 개요

| 항목 | 내용 |
| --- | --- |
| 메서드 | GET / POST / PUT / DELETE |
| URI |  |
| 목적 |  |
| 인증 필요 여부 | Y/N |

## 3. 요청 명세

| 파라미터 | 타입 | 필수 여부 | 설명 | 예시 |
| --- | --- | --- | --- | --- |
|  |  | Y/N |  |  |

## 4. 응답 명세

| 항목 | 타입 | 설명 | 예시 |
| --- | --- | --- | --- |
|  |  |  |  |

## 5. 오류 코드

| 코드 | 설명 | 조치 방법 |
| --- | --- | --- |
| 400 |  |  |
| 500 |  |  |

## 6. 예외 및 운영 기준

- 타임아웃 기준
- 재시도 정책
- 로그 기준
- 호출량 제한 여부

## 7. 샘플 기입 예시

API 예시:

- 메서드: POST
- URI: `/api/v1/requests`
- 목적: 구매 요청 등록
- 요청 파라미터: title, reason, amount
- 응답 항목: requestId, status, createdAt

공공 SI 예시:

- 메서드: POST
- URI: `/api/complaints`
- 목적: 민원 접수 등록
- 요청 파라미터: complaintTitle, content, citizenId, departmentCode
- 응답 항목: complaintId, receiptNo, status
