/* カレンダー挿入アドイン：ユーザー指定に合わせたロジック */
(function () {
  // ユーザー指定: 週開始=月曜、フォーマット=YYYY/MM/DD
  let current = new Date();
  const weekStart = 1; // 月曜始まり固定
  const format = "YYYY/MM/DD"; // 固定
  let holidays = {};

  Office.onReady(async () => {
    document.getElementById("prev").onclick  = () => { shiftMonth(-1); };
    document.getElementById("next").onclick  = () => { shiftMonth(1); };
    document.getElementById("today").onclick = () => { current = new Date(); render(); };

    // 祝日読み込み（ローカル JSON）
    try {
      const res = await fetch('holidays.json');
      holidays = await res.json();
    } catch(err) {
      console.warn('祝日データの読み込みに失敗', err);
      holidays = {};
    }

    render();
  });

  function shiftMonth(delta) {
    current = new Date(current.getFullYear(), current.getMonth() + delta, 1);
    render();
  }

  function render() {
    const y = current.getFullYear();
    const m = current.getMonth(); // 0-11
    const first = new Date(y, m, 1);
    const last  = new Date(y, m + 1, 0);
    const title = `${y}年${m + 1}月`;
    document.getElementById("title").textContent = title;

    // 曜日ヘッダ（月曜始まり）
    const wk = document.getElementById("weeknames");
    wk.innerHTML = "";
    const namesMonStart = ["月","火","水","木","金","土","日"];
    namesMonStart.forEach(n => {
      const d = document.createElement("div");
      d.className = "weekdays";
      d.textContent = n;
      wk.appendChild(d);
    });

    // 先頭インデント計算
    const startDay = ((first.getDay() - weekStart) + 7) % 7;
    const totalCells = startDay + last.getDate();
    const rows = Math.ceil(totalCells / 7);
    const grid = document.getElementById("calendar");
    grid.innerHTML = "";

    // 今日
    const today = new Date();
    const isSameDate = (a, b) => a.getFullYear() === b.getFullYear() && a.getMonth() === b.getMonth() && a.getDate() === b.getDate();

    for (let r = 0; r < rows; r++) {
      for (let c = 0; c < 7; c++) {
        const idx = r * 7 + c;
        const cell = document.createElement("div");
        cell.className = "cell";

        const dateNum = idx - startDay + 1;
        if (dateNum <= 0 || dateNum > last.getDate()) {
          cell.classList.add("muted");
          cell.textContent = "";
        } else {
          const d = new Date(y, m, dateNum);
          cell.textContent = String(dateNum);

          // 祝日ハイライト: holidays.json に日付があれば祝日扱い
          const key = toKey(d);
          if (holidays[key]) {
            cell.classList.add("holiday");
            cell.title = holidays[key];
          }

          if (isSameDate(d, today)) cell.classList.add("today");

          cell.onclick = () => insertDate(d);
        }
        grid.appendChild(cell);
      }
    }
  }

  function insertDate(dateObj) {
    const txt = formatDate(dateObj);
    Excel.run(async context => {
      const cell = context.workbook.getActiveCell();
      cell.values = [[txt]]; // 値を設定
      // 表示形式も設定
      cell.numberFormat = [["yyyy/mm/dd"]];
      await context.sync();
    }).catch(console.error);
  }

  function formatDate(d) {
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, "0");
    const dd = String(d.getDate()).padStart(2, "0");
    return `${yyyy}/${mm}/${dd}`;
  }

  function toKey(d) {
    const yyyy = d.getFullYear();
    const mm = String(d.getMonth() + 1).padStart(2, "0");
    const dd = String(d.getDate()).padStart(2, "0");
    return `${yyyy}-${mm}-${dd}`;
  }
})();
