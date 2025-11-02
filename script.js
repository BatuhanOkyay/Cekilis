// --- Temel DOM ---
const tabExcel = document.getElementById("tab-excel");
const tabManual = document.getElementById("tab-manual");
const excelTab = document.getElementById("excel-tab");
const manualTab = document.getElementById("manual-tab");
const excelPreview = document.getElementById("excelPreview");
const manualPreview = document.getElementById("manualPreview");
const result = document.getElementById("result");
const status = document.getElementById("status");

let participantList = [];
let manualList = [];
let allWinners = [];

// Tablar
tabExcel.addEventListener("click", () => {
  tabExcel.classList.add("active");
  tabManual.classList.remove("active");
  excelTab.classList.remove("hidden");
  manualTab.classList.add("hidden");
});
tabManual.addEventListener("click", () => {
  tabManual.classList.add("active");
  tabExcel.classList.remove("active");
  manualTab.classList.remove("hidden");
  excelTab.classList.add("hidden");
});

// Fullscreen
document.getElementById("fullscreenBtn").addEventListener("click", async () => {
  try {
    if (!document.fullscreenElement)
      await document.documentElement.requestFullscreen();
    else await document.exitFullscreen();
  } catch (e) {
    console.warn(e);
  }
});

// Excel yükleme
document.getElementById("excelFile").addEventListener("change", async (e) => {
  const file = e.target.files[0];
  if (!file) return;
  const data = await file.arrayBuffer();
  const workbook = XLSX.read(data);
  const sheet = workbook.Sheets[workbook.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(sheet, { header: 1 });
  participantList = rows
    .filter((r) => r[0] && r[1])
    .map((r) => ({ number: r[0], name: r[1] }));
  excelPreview.innerHTML = participantList
    .map((p) => `<div class="item">${p.number} — ${p.name}</div>`)
    .join("");
  status.textContent = `Excel: ${participantList.length} kişi yüklü`;
});

// Manuel ekleme
document.getElementById("addNameBtn").addEventListener("click", () => {
  const input = document.getElementById("manualInput");
  const name = input.value.trim();
  if (!name) return;
  manualList.push({ number: manualList.length + 1, name });
  input.value = "";
  manualPreview.innerHTML = manualList
    .map((p) => `<div class="item">${p.number} — ${p.name}</div>`)
    .join("");
  status.textContent = `Manuel: ${manualList.length} kişi`;
});

// Çekiliş başlat
document.getElementById("drawButton").addEventListener("click", async () => {
  const count = parseInt(document.getElementById("winnerCount").value) || 0;
  const fromExcel = !excelTab.classList.contains("hidden");
  const names = fromExcel ? participantList : manualList;
  if (names.length === 0 || count < 1) {
    alert("Katılımcı listesi veya kazanan sayısı eksik!");
    return;
  }

  await countdown();

  // mevcut kazananlar hariç liste oluştur
  const available = names.filter(
    (p) => !allWinners.some((w) => w.number === p.number)
  );
  if (available.length === 0) {
    alert("🎉 Tüm katılımcılar zaten kazandı!");
    return;
  }

  if (available.length < count) {
    if (
      !confirm(
        `Sadece ${available.length} uygun katılımcı var. Hepsini seçmek ister misin?`
      )
    )
      return;
  }

  const winners = [];
  for (let i = 0; i < count; i++) {
    const winner = await pickAndAnimate(available);
    if (!winner) continue; // yeni eklendi: aynı kişi varsa geç
    winners.push(winner);

    // Seçilen kişiyi listeden çıkar
    const idx = available.findIndex((a) => a.number === winner.number);
    if (idx > -1) available.splice(idx, 1);

    allWinners.push(winner);
    await new Promise((r) => setTimeout(r, 800));
  }

  showWinners(allWinners);
  triggerConfetti();
  document.getElementById("downloadBtn").disabled = false;
  document.getElementById("downloadBtn").onclick = () =>
    downloadWinnersExcel(allWinners);
  status.textContent = `Toplam kazanan: ${allWinners.length}`;
});

// Temizle
document.getElementById("clearButton").addEventListener("click", () => {
  participantList = [];
  manualList = [];
  allWinners = [];
  excelPreview.innerHTML = "";
  manualPreview.innerHTML = "";
  result.innerHTML = "";
  document.getElementById("downloadBtn").disabled = true;
  status.textContent = "Beklemede";
});

// Countdown
async function countdown() {
  const countdownEl = document.createElement("div");
  countdownEl.className = "countdown";
  document.body.appendChild(countdownEl);
  const texts = ["3", "2", "1", "🎉"];
  for (let i = 0; i < texts.length; i++) {
    countdownEl.textContent = texts[i];
    countdownEl.style.color = i === 3 ? "var(--accent-b)" : "var(--accent-a)";
    await new Promise((r) => setTimeout(r, i === 3 ? 600 : 900));
  }
  countdownEl.remove();
}

// --- Güncellenmiş pickAndAnimate ---
async function pickAndAnimate(pool) {
  const rolling = document.createElement("div");
  rolling.className = "rolling";
  result.innerHTML = "";
  result.appendChild(rolling);

  const rounds = 40;
  for (let i = 0; i < rounds; i++) {
    const candidate = pool[Math.floor(Math.random() * pool.length)];
    rolling.textContent = `${candidate.number} — ${candidate.name}`;
    await new Promise((r) => setTimeout(r, 40 + i * 8));
  }

  // Yeni kazanan seçimi (tekrarlananları hariç tut)
  let winner;
  let attempts = 0;
  do {
    winner = pool[Math.floor(Math.random() * pool.length)];
    attempts++;
    if (attempts > 10) {
      alert("⚠ Uygun yeni kazanan bulunamadı, tüm kişiler zaten kazandı!");
      return null;
    }
  } while (allWinners.some((w) => w.number === winner.number));

  // kazanan zaten varsa uyar
  if (allWinners.some((w) => w.number === winner.number)) {
    alert(`⚠ ${winner.name} zaten kazananlar arasında!`);
    return null;
  }

  rolling.textContent = `${winner.number} — ${winner.name}`;
  rolling.classList.add("winner-announce");

  const final = document.createElement("div");
  final.className = "winner-final";
  final.innerHTML = `🏆 Kazanan: <strong>${winner.number} — ${winner.name}</strong>`;
  result.appendChild(final);

  confetti({
    particleCount: 80,
    spread: 70,
    origin: { x: 0.5, y: 0.4 },
  });

  playWinSound();
  return winner;
}

// Kazananları göster
function showWinners(winners) {
  result.innerHTML = "<h2>🎉 Kazananlar</h2>";
  winners.forEach((p, i) => {
    const div = document.createElement("div");
    div.className = "winner";
    div.innerHTML = `<div class="rank">${i + 1}</div><div class="info"><strong>${p.number}</strong> — ${p.name}</div>`;
    result.appendChild(div);
  });
}

// Uzun confetti animasyonu
function triggerConfetti() {
  const duration = 3000;
  const end = Date.now() + duration;
  (function frame() {
    confetti({ particleCount: 5, angle: 60, spread: 55, origin: { x: 0 } });
    confetti({ particleCount: 5, angle: 120, spread: 55, origin: { x: 1 } });
    if (Date.now() < end) requestAnimationFrame(frame);
  })();
}

// Excel indir
function downloadWinnersExcel(winners) {
  const data = [
    ["Sıra", "Numara", "İsim"],
    ...winners.map((p, i) => [i + 1, p.number, p.name]),
  ];
  const ws = XLSX.utils.aoa_to_sheet(data);
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, "Kazananlar");
  XLSX.writeFile(wb, "kazananlar.xlsx");
}

// Kazanma sesi
function playWinSound() {
  try {
    const ctx = new (window.AudioContext || window.webkitAudioContext)();
    const o = ctx.createOscillator();
    const g = ctx.createGain();
    o.type = "sine";
    o.frequency.setValueAtTime(440, ctx.currentTime);
    o.frequency.exponentialRampToValueAtTime(880, ctx.currentTime + 0.15);
    g.gain.setValueAtTime(0.0001, ctx.currentTime);
    g.gain.exponentialRampToValueAtTime(0.2, ctx.currentTime + 0.02);
    g.gain.exponentialRampToValueAtTime(0.0001, ctx.currentTime + 0.5);
    o.connect(g);
    g.connect(ctx.destination);
    o.start();
    setTimeout(() => {
      o.stop();
      ctx.close();
    }, 600);
  } catch (e) {
    /* ignore on unsupported devices */
  }
}