# drug-info

일상에서 자주 쓰는 약물의 기본 정보와 GHS 분류를 **PubChem 공식 API**로 조회하는 Node.js 도구입니다. 웹 페이지를 스크래핑하지 않습니다.

## 사용법

Node.js 18 이상이 필요합니다. 외부 패키지는 쓰지 않습니다.

```bash
node drug_info.mjs ibuprofen acetaminophen
```

영문 성분명으로 입력하세요.

## 데이터 출처

| 항목 | API |
|---|---|
| 이름 → CID | PUG REST `/compound/name/{name}/cids/JSON` |
| 기본 정보 (분자식, 분자량, IUPAC명, SMILES, XLogP) | PUG REST `/compound/cid/{cid}/property/.../JSON` |
| GHS 분류 | PUG View `/data/compound/{cid}/JSON?heading=GHS Classification` |

- 결과마다 PubChem 화합물 페이지와 호출한 API 링크를 출처로 함께 출력합니다.
- 요청은 초당 5회를 넘지 않습니다 (요청 간 최소 210ms). 503 응답이 오면 잠시 기다렸다 다시 시도합니다.

## 주의

- **GHS 분류는 복용 부작용이 아닙니다.** 순수 화학물질(원료)을 취급할 때의 위험 분류입니다.
- **병용 주의 정보는 PubChem 출처가 아닙니다.** 일반 참고용으로 직접 정리한 작은 표이며, 의료 전문가의 검토를 받지 않았습니다. 실제 서비스에는 식약처 DUR(의약품 안전사용서비스) 같은 공식 출처를 쓰세요.
- 이 정보는 참고용이며 의학적 조언을 대체하지 않습니다.

## 프로그램에서 사용

```js
import { lookup } from "./drug_info.mjs";
const result = await lookup("ibuprofen");
```
