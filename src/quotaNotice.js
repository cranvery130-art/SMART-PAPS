// 서버(Firebase) 하루 무료 사용량이 다 찼을 때 보여 주는 안내 카드.
// Firestore 무료 한도는 미국 서부 시간 자정에 다시 채워져요(한국 시간 오후 5시, 미국 서머타임 때는 오후 4시).
// 홈페이지(양쌤스튜디오)의 안내 카드와 같은 모양(남색 카드·코트 주황 줄·시계 아이콘)이에요.
// resource-exhausted 오류일 때만 떠요. 인터넷 끊김 같은 다른 오류에는 뜨지 않아요.

const MESSAGE = "오늘 서버가 쓸 수 있는 양을 다 써서 기록을 불러오거나 저장하지 못하고 있어요. 그동안 잰 기록은 종이에 적어 두었다가 다시 열리면 입력해 주세요.";

export function isQuotaError(e) {
  const c = String((e && e.code) || "");
  const m = String((e && e.message) || "");
  return /resource-exhausted/.test(c) || /quota/i.test(m);
}

// 다시 열리는 시각을 한국 시간으로: "오늘 오후 5시" / "내일 오후 4시"
export function quotaResetLabel(now = new Date()) {
  const part = (tz, d) => {
    const p = {};
    new Intl.DateTimeFormat("en-US", { timeZone: tz, hourCycle: "h23", year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit" })
      .formatToParts(d).forEach((x) => { p[x.type] = x.value; });
    return p;
  };
  const la = part("America/Los_Angeles", now);
  const passed = ((+la.hour % 24) * 3600 + +la.minute * 60 + +la.second) * 1000;
  const reset = new Date(now.getTime() + 86400000 - passed);
  const r = part("Asia/Seoul", reset);
  const n = part("Asia/Seoul", now);
  const h = +r.hour % 24;
  const day = r.year + r.month + r.day === n.year + n.month + n.day ? "오늘" : "내일";
  return `${day} ${h < 12 ? "오전" : "오후"} ${h % 12 || 12}시`;
}

const CSS = `
.qnote{position:fixed;left:12px;right:12px;top:max(12px,env(safe-area-inset-top));z-index:2147483000;margin:0 auto;max-width:620px;box-sizing:border-box;display:grid;grid-template-columns:auto 1fr auto;gap:14px 16px;align-items:center;background:#1D2747;color:#FFFDF8;border-radius:18px;padding:18px 20px;box-shadow:0 12px 32px rgba(29,39,71,.32);border-left:6px solid #E2622B;font-family:'IBM Plex Sans KR','Apple SD Gothic Neo','Malgun Gothic',system-ui,sans-serif;animation:qnoteIn .3s ease-out}
@keyframes qnoteIn{from{opacity:0;transform:translateY(-8px)}to{opacity:1;transform:none}}
.qnote .qic{width:44px;height:44px;border-radius:50%;background:#E2622B;color:#fff;display:grid;place-items:center}.qnote .qic svg{width:24px;height:24px}
.qnote .qbody b{display:block;font-size:18px;line-height:1.35;margin-bottom:4px;color:#fff}.qnote .qbody p{margin:0;font-size:14.5px;line-height:1.6;color:rgba(255,253,248,.86);word-break:keep-all}
.qnote .qwhen{background:#FFFDF8;color:#1D2747;border-radius:14px;padding:9px 14px;text-align:center;min-width:112px}.qnote .qwhen small{display:block;font-size:12px;color:#4B5373;font-weight:600}.qnote .qwhen strong{display:block;font-size:19px;color:#E2622B;white-space:nowrap}
.qnote .qic,.qnote .qbody{grid-row:1/3}.qnote .qok{grid-column:3;min-height:44px;padding:0 18px;border:1px solid rgba(255,253,248,.35);background:transparent;color:#FFFDF8;border-radius:12px;font:inherit;font-size:15px;font-weight:600;cursor:pointer}
.qnote .qok:focus-visible{outline:2px solid #E2622B;outline-offset:2px}
@media (max-width:640px){.qnote{grid-template-columns:auto 1fr;padding:16px 14px;gap:12px}.qnote .qwhen{grid-column:1/-1;display:flex;justify-content:space-between;align-items:center;text-align:left}.qnote .qbody b{font-size:17px}.qnote .qic,.qnote .qbody{grid-row:auto}.qnote .qok{grid-column:1/-1;width:100%}}
@media (prefers-reduced-motion:reduce){.qnote{animation:none}}
`;

let closedAt = 0;

export function showQuotaNotice() {
  if (typeof document === "undefined" || !document.body) return;
  if (document.getElementById("qnote")) return;
  if (closedAt && Date.now() - closedAt < 10 * 60 * 1000) return; // 닫은 뒤 10분 동안은 다시 띄우지 않아요
  if (!document.getElementById("qnote-style")) {
    const st = document.createElement("style");
    st.id = "qnote-style";
    st.textContent = CSS;
    document.head.appendChild(st);
  }
  const box = document.createElement("div");
  box.id = "qnote";
  box.className = "qnote";
  box.setAttribute("role", "alertdialog");
  box.setAttribute("aria-labelledby", "qnote-title");
  box.innerHTML = `<span class="qic" aria-hidden="true"><svg viewBox="0 0 20 20" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round"><circle cx="10" cy="10" r="7.5"/><path d="M10 5.5V10l3 2"/></svg></span>
<div class="qbody"><b id="qnote-title">잠시 쉬어 가는 중이에요</b><p></p></div>
<div class="qwhen"><small>다시 열려요</small><strong></strong></div>
<button type="button" class="qok">확인했어요</button>`;
  box.querySelector("p").textContent = MESSAGE;
  box.querySelector("strong").textContent = quotaResetLabel() + "쯤";
  box.querySelector(".qok").addEventListener("click", () => { closedAt = Date.now(); box.remove(); });
  document.body.appendChild(box);
}

// 오류를 넘겨주면 한도 오류일 때만 카드를 띄워요. 한도 오류였으면 true.
export function noteQuota(e) {
  if (!isQuotaError(e)) return false;
  showQuotaNotice();
  return true;
}
