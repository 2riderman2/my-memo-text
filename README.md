
(async () => {
  "use strict";

  // SharePoint全ファイル一覧CSVから選んだ
  // ファイル本体をごみ箱に移動する。
  // 旧バージョンだけを削除するコードではありません。

  const MAX_PER_RUN = 10;
  const PAUSE_MS = 400;

  const sleep = ms =>
    new Promise(r => setTimeout(r, ms));

  const m = location.pathname.match(
    /^\/(sites|teams)\/([^/]+)/i
  );

  if (
    !m ||
    !location.hostname.endsWith(".sharepoint.com")
  ) {
    alert("対象のSharePointサイトで実行してください");
    return;
  }

  const site =
    `${location.origin}/${m[1]}/${m[2]}`;

  const sitePrefix =
    new URL(site).pathname.toLowerCase() + "/";

  const accept = "application/json;odata=verbose";

  const pathApi = path =>
    `${site}/_api/web/` +
    `GetFileByServerRelativePath(decodedurl='` +
    `${encodeURIComponent(path.replace(/'/g, "''"))}')`;

  // ---------- CSV解析 ----------

  function csvParse(src) {
    const rows = [];
    let row = [];
    let cell = "";
    let quoted = false;

    src = src.replace(/^\uFEFF/, "");

    for (let i = 0; i < src.length; i++) {
      const c = src[i];

      if (quoted) {
        if (c === '"' && src[i + 1] === '"') {
          cell += '"';
          i++;
        } else if (c === '"') {
          quoted = false;
        } else {
          cell += c;
        }
      } else if (c === '"') {
        quoted = true;
      } else if (c === ",") {
        row.push(cell);
        cell = "";
      } else if (c === "\r" || c === "\n") {
        if (c === "\r" && src[i + 1] === "\n") i++;

        row.push(cell);

        if (row.some(x => x !== "")) {
          rows.push(row);
        }

        row = [];
        cell = "";
      } else {
        cell += c;
      }
    }

    if (quoted) {
      throw Error("CSVの引用符が閉じられていません");
    }

    if (cell !== "" || row.length) {
      row.push(cell);
      rows.push(row);
    }

    return rows;
  }

  function csvCell(x) {
    let s = String(x ?? "");

    if (/^\s*[=+@\-]/.test(s)) {
      s = "'" + s;
    }

    return '"' + s.replace(/"/g, '""') + '"';
  }

  function saveCsv(name, head, rows) {
    const pieces = [
      "\uFEFF",
      head.map(csvCell).join(",") + "\r\n"
    ];

    for (let i = 0; i < rows.length; i += 2000) {
      pieces.push(
        rows.slice(i, i + 2000)
          .map(r => r.map(csvCell).join(","))
          .join("\r\n") + "\r\n"
      );
    }

    const blob = new Blob(pieces, {
      type: "text/csv;charset=utf-8"
    });

    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");

    a.href = url;
    a.download = name;

    document.body.appendChild(a);
    a.click();
    a.remove();

    setTimeout(
      () => URL.revokeObjectURL(url),
      60000
    );
  }

  // ---------- 更新日時の比較 ----------

  // 全ファイル一覧v2の日本時間に対応
  function modifiedMillis(s) {
    s = String(s ?? "").trim();

    if (
      /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/i
        .test(s)
    ) {
      return Date.parse(s);
    }

    const z =
      /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$/
        .exec(s);

    if (!z) return NaN;

    const [y, mo, d, h, mi, sec] =
      z.slice(1).map(Number);

    const localAsUtc = Date.UTC(
      y, mo - 1, d, h, mi, sec || 0
    );

    const check = new Date(localAsUtc);

    if (
      check.getUTCFullYear() !== y ||
      check.getUTCMonth() !== mo - 1 ||
      check.getUTCDate() !== d ||
      check.getUTCHours() !== h ||
      check.getUTCMinutes() !== mi
    ) {
      return NaN;
    }

    return localAsUtc - 9 * 3600000;
  }

  // ---------- REST API ----------

  function waitTime(res, attempt) {
    const sec = Number(
      res.headers.get("Retry-After")
    );

    return Number.isFinite(sec) && sec > 0
      ? sec * 1000
      : Math.min(1500 * 2 ** attempt, 60000);
  }

  async function getJson(url) {
    for (let attempt = 0; attempt < 7; attempt++) {
      let response;

      try {
        response = await fetch(url, {
          credentials: "same-origin",
          headers: { Accept: accept }
        });
      } catch (e) {
        if (attempt === 6) throw e;

        await sleep(
          Math.min(1500 * 2 ** attempt, 60000)
        );
        continue;
      }

      if (response.ok) {
        return (await response.json()).d;
      }

      const msg = (await response.text())
        .slice(0, 180);

      if (
        ![429, 500, 502, 503, 504].includes(
          response.status
        ) ||
        attempt === 6
      ) {
        throw Error(
          `HTTP ${response.status}: ${msg}`
        );
      }

      await sleep(waitTime(response, attempt));
    }
  }

  async function getLiveFile(path) {
    const file = await getJson(
      pathApi(path) + "?$expand=ListItemAllFields"
    );

    if (!file?.ListItemAllFields) {
      throw Error(
        "ファイルのリスト項目情報が取得できません"
      );
    }

    return file;
  }

  // ---------- ファイル照合 ----------

  function verify(file, rec) {
    const item = file.ListItemAllFields;

    if (file.Exists === false) {
      throw Error("ファイルが存在しません");
    }

    if (String(file.Name ?? "") !== rec.name) {
      throw Error("ファイル名不一致");
    }

    if (String(item.FileRef ?? "") !== rec.path) {
      throw Error("ファイルパス不一致");
    }

    if (Number(item.Id) !== rec.id) {
      throw Error(
        "ファイルID不一致（別ファイルの可能性）"
      );
    }

    if (
      rec.size !== null &&
      Number(file.Length) !== rec.size
    ) {
      throw Error(
        "ファイルサイズがCSVと不一致"
      );
    }

    const actual = Date.parse(
      item.Modified ?? ""
    );

    if (
      !Number.isFinite(actual) ||
      !Number.isFinite(rec.modified) ||
      Math.abs(actual - rec.modified) >= 1000
    ) {
      throw Error(
        "最終更新日時がCSVと不一致" +
        "（更新済みの可能性）"
      );
    }

    return {
      modified: actual,
      size: Number(file.Length)
    };
  }

  // ---------- RequestDigest ----------

  let digest = null;
  let digestExpires = 0;

  async function getDigest() {
    if (
      digest &&
      Date.now() < digestExpires
    ) {
      return digest;
    }

    const res = await fetch(
      site + "/_api/contextinfo",
      {
        method: "POST",
        credentials: "same-origin",
        headers: { Accept: accept }
      }
    );

    if (!res.ok) {
      throw Error(
        "認証用トークン取得失敗 HTTP " +
        res.status
      );
    }

    const obj = (await res.json())
      .d?.GetContextWebInformation;

    if (!obj?.FormDigestValue) {
      throw Error(
        "認証用トークンが取得できません"
      );
    }

    digest = obj.FormDigestValue;

    digestExpires =
      Date.now() +
      Math.max(
        60,
        Number(
          obj.FormDigestTimeoutSeconds || 1800
        ) - 120
      ) * 1000;

    return digest;
  }

  // ---------- ごみ箱への移動 ----------

  async function recycleFile(path) {
    // 移動要求は自動再試行しない

    const res = await fetch(
      pathApi(path) + "/recycle()",
      {
        method: "POST",
        credentials: "same-origin",
        headers: {
          Accept: accept,
          "X-RequestDigest": await getDigest()
        }
      }
    );

    if (!res.ok) {
      throw Error(
        `ごみ箱への移動失敗 HTTP ${res.status}: ` +
        (await res.text()).slice(0, 140)
      );
    }
  }

  // ---------- 操作パネル ----------

  document.getElementById(
    "sp-selected-recycle"
  )?.remove();

  const panel = document.createElement("section");
  panel.id = "sp-selected-recycle";

  panel.style.cssText = [
    "position:fixed",
    "right:12px",
    "top:12px",
    "width:min(520px,92vw)",
    "z-index:2147483647",
    "background:#fff",
    "color:#111",
    "border:2px solid #b33",
    "border-radius:10px",
    "padding:16px",
    "font:14px/1.5 sans-serif",
    "box-shadow:0 4px 20px #0005",
    "max-height:88vh",
    "overflow:auto"
  ].join(";");

  panel.innerHTML = `
    <strong>
      CSVで選んだファイル本体をごみ箱へ移動
    </strong>

    <p>
      旧バージョンだけの削除ではありません。
      <br>
      最初は最大${MAX_PER_RUN}件まで実行します。
    </p>

    <input type="file" accept=".csv" data-file>

    <p data-status>CSVを選択してください</p>

    <button data-check>
      ① 対象を事前確認
    </button>

    <button data-delete disabled>
      ② ごみ箱へ移動
    </button>

    <button data-stop disabled>
      停止
    </button>

    <button data-log disabled>
      結果CSV保存
    </button>
  `;

  document.body.appendChild(panel);

  const el = n =>
    panel.querySelector(`[data-${n}]`);

  const ui = {
    file: el("file"),
    check: el("check"),
    del: el("delete"),
    stop: el("stop"),
    log: el("log"),
    status: el("status")
  };

  const message = s => {
    ui.status.textContent = s;
    console.log(s);
  };

  const head = [
    "結果",
    "ライブラリ名",
    "ファイルID",
    "ファイル名",
    "ファイルパス",
    "詳細"
  ];

  let plan = [];
  let report = [];
  let busy = false;
  let stopped = false;

  ui.file.onchange = () => {
    plan = [];
    report = [];
    ui.del.disabled = true;
    ui.log.disabled = true;

    message(
      "CSV変更：事前確認をやり直してください"
    );
  };

  ui.log.onclick = () => {
    saveCsv(
      "SharePoint_ファイル削除結果.csv",
      head,
      report
    );
  };

  ui.stop.onclick = () => {
    stopped = true;

    message(
      "停止要求を受け付けました。" +
      "現在の通信が終わったら停止します"
    );
  };

  // ---------- 事前確認 ----------

  ui.check.onclick = async () => {
    if (busy) return;

    if (!ui.file.files.length) {
      alert("CSVを指定してください");
      return;
    }

    busy = true;
    ui.file.disabled = true;
    ui.check.disabled = true;
    ui.del.disabled = true;
    ui.log.disabled = true;

    stopped = false;
    report = [];
    plan = [];

    try {
      const data = csvParse(
        await ui.file.files[0].text()
      );

      const columns = data.shift();

      if (!columns) {
        throw Error("CSVが空です");
      }

      const at = name =>
        columns.indexOf(name);

      const idCol = at("ファイルID") >= 0
        ? at("ファイルID")
        : at("ID");

      const nameCol = at("ファイル名");
      const pathCol = at("ファイルパス");

      const modifiedCol =
        at("最終更新日時");

      const sizeCol = at("サイズ_バイト");

      if (
        [idCol, nameCol, pathCol, modifiedCol]
          .some(x => x < 0)
      ) {
        throw Error(
          "ファイルID、ファイル名、" +
          "ファイルパス、最終更新日時の列が必要です"
        );
      }

      const seen = new Set();
      const raw = [];

      for (const r of data) {
        const path = String(
          r[pathCol] ?? ""
        ).trim();

        if (
          !path &&
          !String(r[nameCol] ?? "").trim()
        ) {
          continue;
        }

        const name = String(
          r[nameCol] ?? ""
        );

        const idString = String(
          r[idCol] ?? ""
        ).trim();

        const id = Number(idString);

        const ms = modifiedMillis(
          r[modifiedCol]
        );

        const sizeString = sizeCol < 0
          ? ""
          : String(r[sizeCol] ?? "").trim();

        const size = sizeString === ""
          ? null
          : Number(sizeString);

        const rec = {
          path,
          name,
          id,
          modified: ms,
          size,
          lib: at("ライブラリ名") >= 0
            ? String(
                r[at("ライブラリ名")] ?? ""
              )
            : ""
        };

        if (
          !path.startsWith("/") ||
          !path.toLowerCase().startsWith(
            sitePrefix
          ) ||
          !name ||
          !/^\d+$/.test(idString) ||
          !Number.isSafeInteger(id) ||
          id < 1 ||
          !Number.isFinite(ms) ||
          (
            size !== null &&
            (
              !Number.isSafeInteger(size) ||
              size < 0
            )
          )
        ) {
          throw Error(
            "CSVに不正なパス・ID・日時・" +
            "サイズがあります: " +
            (name || path)
          );
        }

        // サイトの管理用フォルダは除外
        if (
          /\/(?:Forms|SitePages)\//i
            .test(path)
        ) {
          throw Error(
            "システム関連のフォルダは" +
            "安全上対象外です: " +
            path
          );
        }

        if (seen.has(path)) {
          throw Error(
            "同じパスがCSVに重複しています: " +
            path
          );
        }

        seen.add(path);
        raw.push(rec);
      }

      if (!raw.length) {
        throw Error("ファイルがありません");
      }

      message(
        `事前確認中：${raw.length}件`
      );

      for (let i = 0; i < raw.length; i++) {
        if (stopped) break;

        const rec = raw[i];

        try {
          const file = await getLiveFile(
            rec.path
          );

          const state = verify(file, rec);

          plan.push({
            ...rec,
            snapshot: state
          });

          report.push([
            "確認済・未実行",
            rec.lib,
            rec.id,
            rec.name,
            rec.path,
            "内容一致（削除未実行）"
          ]);

        } catch (e) {
          report.push([
            "対象外",
            rec.lib,
            rec.id,
            rec.name,
            rec.path,
            String(e.message)
          ]);
        }

        if (
          (i + 1) % 10 === 0 ||
          i === raw.length - 1
        ) {
          message(
            `事前確認 ${i + 1}/${raw.length}` +
            ` / 一致 ${plan.length}`
          );
        }

        await sleep(100);
      }

      const eligible = plan.length;
      const skipped = report.length - eligible;

      console.table(
        report.map(x => ({
          状態: x[0],
          ファイル: x[3],
          理由: x[5]
        }))
      );

      ui.log.disabled = false;

      if (!stopped && eligible) {
        ui.del.disabled = false;
      }

      message(
        `事前確認完了：一致 ${eligible}件 / ` +
        `対象外 ${skipped}件。` +
        `最大${Math.min(MAX_PER_RUN, eligible)}件を` +
        `ごみ箱に移動できます`
      );

    } catch (e) {
      console.error(e);
      message(
        "事前確認エラー: " + e.message
      );

    } finally {
      busy = false;
      ui.file.disabled = false;
      ui.check.disabled = false;
      ui.stop.disabled = true;
    }
  };

  // ---------- 削除処理 ----------

  ui.del.onclick = async () => {
    if (busy || !plan.length) {
      return;
    }

    const n = Math.min(
      MAX_PER_RUN,
      plan.length
    );

    const answer = prompt(
      "ファイル本体（過去バージョンを含む）を" +
      "SharePointのごみ箱に移動します。\n" +
      `対象：最大${n}件\n\n` +
      "移動する場合だけ\n" +
      `「ごみ箱へ移動 ${n}」` +
      "と入力してください。"
    );

    if (
      answer !== `ごみ箱へ移動 ${n}`
    ) {
      message(
        "キャンセル：ファイルは削除していません"
      );
      return;
    }

    busy = true;
    stopped = false;

    ui.file.disabled = true;
    ui.del.disabled = true;
    ui.check.disabled = true;
    ui.stop.disabled = false;

    const targets = plan.slice(0, n);

    try {
      for (
        let i = 0;
        i < targets.length;
        i++
      ) {
        if (stopped) break;

        const rec = targets[i];

        let outcome = "見送り";
        let detail = "";

        try {
          // 削除直前にもう一度確認
          const file = await getLiveFile(
            rec.path
          );

          const live = verify(file, rec);

          if (
            live.modified !==
              rec.snapshot.modified ||
            live.size !==
              rec.snapshot.size
          ) {
            detail =
              "事前確認後に変更されたため見送り";

          } else {
            // ごみ箱への移動要求
            await recycleFile(rec.path);

            outcome = "移動要求成功";
            detail =
              "SharePointのごみ箱への" +
              "移動要求を受理";
          }

        } catch (e) {
          outcome = "失敗・要確認";
          detail = String(e.message);
        }

        const resultRow = report.find(
          r => r[4] === rec.path
        );

        if (resultRow) {
          resultRow[0] = outcome;
          resultRow[5] = detail;
        } else {
          report.push([
            outcome,
            rec.lib,
            rec.id,
            rec.name,
            rec.path,
            detail
          ]);
        }

        message(
          `移動処理 ${i + 1}/${targets.length}：` +
          `${outcome} / ${rec.name}`
        );

        ui.log.disabled = false;

        await sleep(PAUSE_MS);
      }

      message(
        "処理終了。結果CSVを保存し、" +
        "SharePointのごみ箱を確認してください"
      );

    } finally {
      busy = false;
      ui.file.disabled = false;
      ui.check.disabled = false;
      ui.stop.disabled = true;
      ui.log.disabled = false;

      if (report.length) {
        saveCsv(
          "SharePoint_ファイル削除結果.csv",
          head,
          report
        );
      }
    }
  };

  message(
    "CSVを指定し、まず事前確認を実行してください"
  );
})();
