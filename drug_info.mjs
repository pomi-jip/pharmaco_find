// 일상 약물 정보 조회기 (PubChem 공식 API만 사용, 웹 스크래핑 없음)
// - PUG REST : 이름 -> CID, 기본 속성
// - PUG View : 'GHS Classification' 섹션만 (heading 파라미터)
// - 요청 속도: 초당 5회 이하 (요청 간 최소 210ms)
// - 병용 주의 정보는 PubChem 출처가 아닌 직접 정리한 참고표 (의학적 조언 아님)
// 사용법: node drug_info.mjs ibuprofen acetaminophen

const PUG_REST = "https://pubchem.ncbi.nlm.nih.gov/rest/pug";
const PUG_VIEW = "https://pubchem.ncbi.nlm.nih.gov/rest/pug_view";
const PAGE = (cid) => `https://pubchem.ncbi.nlm.nih.gov/compound/${cid}`;

// ---- 레이트 리미터: 직렬화된 큐로 요청 간 최소 간격 보장 ----
const MIN_INTERVAL_MS = 1000 / 5 + 10;
let chain = Promise.resolve();
let last = 0;
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));
function throttle() {
  const p = chain.then(async () => {
    const wait = last + MIN_INTERVAL_MS - Date.now();
    if (wait > 0) await sleep(wait);
    last = Date.now();
  });
  chain = p;
  return p;
}

async function getJson(url, retries = 3) {
  for (let i = 0; i < retries; i++) {
    await throttle();
    const res = await fetch(url, { headers: { "User-Agent": "drug-info-app/0.1" } });
    if (res.ok) return res.json();
    if (res.status === 404) return null;
    if (res.status === 503 && i < retries - 1) { await sleep(2 ** i * 1000); continue; } // 과부하
    throw new Error(`HTTP ${res.status} ${url}`);
  }
  return null;
}

async function nameToCid(name) {
  const url = `${PUG_REST}/compound/name/${encodeURIComponent(name)}/cids/JSON`;
  const d = await getJson(url);
  return { cid: d?.IdentifierList?.CID?.[0] ?? null, url };
}

async function basicProperties(cid) {
  const props = "Title,MolecularFormula,MolecularWeight,IUPACName,SMILES,XLogP";
  const url = `${PUG_REST}/compound/cid/${cid}/property/${props}/JSON`;
  const d = await getJson(url);
  return { props: d?.PropertyTable?.Properties?.[0] ?? {}, url };
}

async function ghsClassification(cid) {
  const url = `${PUG_VIEW}/data/compound/${cid}/JSON?heading=${encodeURIComponent("GHS Classification")}`;
  const d = await getJson(url);
  const g = { pictograms: new Set(), signal: new Set(), hazards: new Set(), precautions: new Set(), sources: new Set() };
  if (!d) return { ghs: g, url };
  const refs = Object.fromEntries((d.Record?.Reference ?? []).map((r) => [r.ReferenceNumber, r]));
  const walk = function* (secs) { for (const s of secs ?? []) { yield s; yield* walk(s.Section); } };
  for (const sec of walk(d.Record?.Section)) {
    for (const info of sec.Information ?? []) {
      const swm = info.Value?.StringWithMarkup ?? [];
      const texts = swm.map((x) => x.String).filter(Boolean);
      switch (info.Name) {
        case "Pictogram(s)": swm.forEach((x) => (x.Markup ?? []).forEach((m) => m.Extra && g.pictograms.add(m.Extra))); break;
        case "Signal": texts.forEach((t) => g.signal.add(t)); break;
        case "GHS Hazard Statements": texts.forEach((t) => g.hazards.add(t)); break;
        case "Precautionary Statement Codes": texts.forEach((t) => g.precautions.add(t)); break;
      }
      const ref = refs[info.ReferenceNumber];
      if (ref?.SourceName) g.sources.add(ref.SourceName);
    }
  }
  return { ghs: g, url };
}

// ---- 병용 참고표 (PubChem 출처 아님) ----
const NSAIDS = new Set(["ibuprofen", "naproxen", "aspirin", "diclofenac", "ketoprofen"]);
const ANTIHIST = [["효능 중복", "다른 항히스타민제(chlorpheniramine, doxylamine 등)", "졸음·항콜린 부작용 증가"],
                  ["충돌", "알코올, 수면제, 진정제", "중추신경 억제 증가"]];
const TABLE = {
  acetaminophen: [
    ["효능 중복", "아세트아미노펜 함유 종합감기약·복합 진통제", "1일 최대량 초과 시 간 손상"],
    ["충돌", "알코올(음주)", "간독성 증가"],
    ["충돌", "warfarin", "장기·고용량 복용 시 INR 상승 가능"],
  ],
  _nsaid: [
    ["효능 중복", "다른 NSAID(ibuprofen, naproxen, aspirin 등)", "위장관 출혈·신장 부담 증가"],
    ["충돌", "warfarin 등 항응고제", "출혈 위험 증가"],
    ["충돌", "SSRI 항우울제(sertraline 등)", "출혈 위험 증가"],
    ["충돌", "ACE 억제제·ARB·이뇨제(혈압약)", "혈압약 효과 감소, 신장 기능 저하"],
    ["충돌", "알코올(음주)", "위장 출혈 위험 증가"],
  ],
  aspirin: [["충돌", "ibuprofen", "저용량 아스피린의 심혈관 보호 효과 방해 가능"]],
  diphenhydramine: ANTIHIST,
  chlorpheniramine: ANTIHIST,
  cetirizine: ANTIHIST,
  loratadine: [["효능 중복", "다른 항히스타민제", "부작용 증가"]],
  pseudoephedrine: [
    ["효능 중복", "phenylephrine 등 다른 비충혈 제거제", "혈압 상승·심계항진"],
    ["충돌", "MAO 억제제", "고혈압 위기 위험"],
  ],
  caffeine: [["효능 중복", "카페인 함유 진통제·커피·에너지음료", "불면·심계항진"]],
  omeprazole: [["충돌", "clopidogrel", "clopidogrel 효과 감소 가능"]],
};
function interactionsFor(name) {
  const n = name.toLowerCase();
  return [...(TABLE[n] ?? []), ...(NSAIDS.has(n) ? TABLE._nsaid : [])];
}

export async function lookup(name) {
  const { cid, url: cidUrl } = await nameToCid(name);
  if (cid == null) return { query: name, error: "PubChem에서 찾을 수 없음", source: cidUrl };
  const { props, url: propsUrl } = await basicProperties(cid);
  const { ghs, url: ghsUrl } = await ghsClassification(cid);
  return {
    query: name, cid, props, ghs, interactions: interactionsFor(name),
    links: {
      "PubChem 화합물 페이지": PAGE(cid),
      "PUG REST (CID 검색)": cidUrl,
      "PUG REST (기본 속성)": propsUrl,
      "PUG View (GHS Classification)": ghsUrl,
    },
  };
}

function print(r) {
  console.log(`\n===== ${r.query} =====`);
  if (r.error) return console.log(r.error, "-", r.source);
  const p = r.props, g = r.ghs, list = (s) => [...s].join(", ") || "-";
  console.log(`CID: ${r.cid}\n이름: ${p.Title}\n분자식: ${p.MolecularFormula}  분자량: ${p.MolecularWeight} g/mol`);
  console.log(`IUPAC명: ${p.IUPACName}\nSMILES: ${p.SMILES}  XLogP: ${p.XLogP}`);
  console.log("\n[GHS 분류]");
  if (!g.signal.size && !g.hazards.size) console.log("  GHS 분류 정보 없음");
  else {
    console.log(`  그림문자: ${list(g.pictograms)}\n  신호어: ${list(g.signal)}\n  유해·위험 문구:`);
    const hz = [...g.hazards];
    hz.slice(0, 12).forEach((h) => console.log("   -", h));
    if (hz.length > 12) console.log(`   ... 외 ${hz.length - 12}건`);
    console.log(`  데이터 제공처: ${[...g.sources].slice(0, 5).join(", ")}`);
  }
  console.log("\n[병용 주의 — 일반 참고용, PubChem 출처 아님]");
  if (!r.interactions.length) console.log("  등록된 참고 정보 없음 (약사·의사와 상담하세요)");
  r.interactions.forEach(([k, o, w]) => console.log(`  [${k}] ${o}: ${w}`));
  console.log("\n[출처]");
  for (const [k, v] of Object.entries(r.links)) console.log(`  ${k}: ${v}`);
}

if (import.meta.url === `file:///${process.argv[1].replace(/\\/g, "/")}`) {
  const names = process.argv.slice(2);
  for (const n of names.length ? names : ["acetaminophen", "ibuprofen"]) print(await lookup(n));
  console.log("\n※ 본 정보는 참고용이며 의학적 조언을 대체하지 않습니다.");
}
