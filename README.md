
(async () => {
  "use strict";

  // CSVで選択したファイル本体をごみ箱へ移動
  // 旧バージョンだけの削除ではありません。
  // 初回は10件上限。事前確認と削除直前の再確認を実施。

  const MAX_PER_RUN = 10;
  const WAIT_MS = 400;

  const sleep = ms =>
    new Promise(r => setTimeout(r, ms));

  const m = location.pathname.match(
    /^\/(sites|teams)\/([^/]+)/i
  );

  if (
    !m ||
    !location.hostname.endsWith(".sharepoint.com")
  ) {
    alert(
      "対象のSharePointサイトで実行してください。"
    );
    return;
  }

  const site =
    `${location.origin}/${m[1]}/${m[2]}`;

  const sitePrefix =
    new URL(site).pathname.toLowerCase() + "/";

  const accept = "application/json;odata=verbose";

  const apiForFile = path =>
    `${site}/_api/web/` +
    `GetFileByServerRelativePath(decodedurl='` +
    `${encodeURIComponent(
      path.replace(/'/g, "''")
    )}')`;

  // ---------- CSV解析 ----------

  function parseCsv(text) {
    text = text.replace(/^\uFEFF/, "");

    const rows = [];
    let row = [];
    let cell = "";
    let quoted = false;

    for (let i = 0; i < text.length; i++) {
      const c = text[i];

      if (quoted) {
        if (
          c === '"' &&
          text[i + 1] === '"'
        ) {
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

      } else if (
        c === "\r" ||
        c === "\n"
      ) {
        if (
          c === "\r" &&
          text[i + 1] === "\n"
        ) {
          i++;
        }

        row.push(cell);
        cell = "";

        if (row.some(x => x !== "")) {
          rows.push(row);
        }

        row = [];

      } else {
        cell += c;
      }
    }

    if (quoted) {
      throw Error(
        "CSVの引用符が閉じられていません"
      );
    }

    if (cell !== "" || row.length) {
      row.push(cell);
      rows.push(row);
    }

    return rows;
  }

  // ---------- 日時変換 ----------

  function timeMs(value) {
    const s = String(value ?? "").trim();

    if (
      /^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d(?:\.\d+)?(?:Z|[+-]\d\d:\d\d)$/i
        .test(s)
    ) {
      return Date.parse(s);
    }

    // 全ファイル一覧CSVの日本時間に対応

    const m =
      /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$/
        .exec(s);

    if (!m) return NaN;

    const [y, mo, d, h, mi, sec] =
      m.slice(1).map(x => Number(x || 0));

    const jstAsUtc = Date.UTC(
      y,
      mo - 1,
      d,
      h,
      mi,
      sec
    );

    const check = new Date(jstAsUtc);

    if (
      check.getUTCFullYear() !== y ||
      check.getUTCMonth() !== mo - 1 ||
      check.getUTCDate() !== d ||
      check.getUTCHours() !== h ||
      check.getUTCMinutes() !== mi ||
      check.getUTCSeconds() !== sec
    ) {
      return NaN;
    }

    return jstAsUtc - 9 * 3600000;
  }

  // ---------- CSV出力 ----------

  function csvCell(value) {
    let s = String(value ?? "");

    if (/^\s*[=+\-@]/.test(s)) {
      s = "'" + s;
    }

    return '"' +
      s.replace(/"/g, '""') +
      '"';
  }

  const logHead = [
    "結果",
    "ライブラリ名",
    "ファイルID",
    "ファイル名",
    "ファイルパス",
    "詳細"
  ];

  let report = [];

  function saveLog() {
    const lines = [
      logHead,
      ...report
    ].map(
      r => r.map(csvCell).join(",")
    );

    const blob = new Blob(
      [
        "\uFEFF",
        lines.join("\r\n"),
        "\r\n"
      ],
      {
        type: "text/csv;charset=utf-8"
      }
    );

    const url = URL.createObjectURL(blob);

    const a = document.createElement("a");

    a.href = url;
    a.download =
      "SharePoint_選択ファイル削除結果.csv";

    document.body.appendChild(a);
    a.click();
    a.remove();

    setTimeout(
      () => URL.revokeObjectURL(url),
      60000
    );
  }

  // ---------- SharePoint GET ----------

  async function getJson(url) {
    for (
      let attempt = 0;
      attempt < 6;
      attempt++
    ) {
      let r;

      try {
        r = await fetch(url, {
          method: "GET",
          credentials: "same-origin",
          headers: {
            Accept: accept
          }
        });

      } catch (e) {
        if (attempt === 5) {
          throw e;
        }

        await sleep(
          Math.min(
            2000 * 2 ** attempt,
            60000
          )
        );

        continue;
      }

      if (r.ok) {
        return (await r.json()).d;
      }

      const status = r.status;

      if (
        ![
          429,
          500,
          502,
          503,
          504
        ].includes(status) ||
        attempt === 5
      ) {
        const error = new Error(
          `HTTP ${status}: ` +
          (await r.text()).slice(0, 150)
        );

        error.status = status;
        throw error;
      }

      const retry =
        r.headers.get("Retry-After");

      const seconds =
        retry === null
          ? NaN
          : Number(retry);

      await sleep(
        Number.isFinite(seconds) &&
        seconds > 0
          ? seconds * 1000
          : Math.min(
              2000 * 2 ** attempt,
              60000
            )
      );
    }
  }

  // ---------- 現在のファイル情報 ----------

  async function getLive(path) {
    const file = await getJson(
      apiForFile(path) +
      "?$expand=ListItemAllFields"
    );

    if (
      !file ||
      !file.ListItemAllFields
    ) {
      throw Error(
        "ファイル情報・リスト項目情報を取得できません"
      );
    }

    return file;
  }

  // ---------- ファイル照合 ----------

  function verify(file, row) {
    const item = file.ListItemAllFields;

    if (file.Exists === false) {
      throw Error(
        "SharePoint上にファイルがありません"
      );
    }

    // 修正箇所：
    // FileRefではなくServerRelativeUrlで照合

    const serverPath = String(
      file.ServerRelativeUrl ?? ""
    );

    if (serverPath !== row.path) {
      console.warn(
        "パス比較",
        {
          CSV: row.path,
          SharePoint: serverPath,
          FileRef:
            item.FileRef ?? "(未取得)"
        }
      );

      throw Error(
        "ファイルパス不一致（ServerRelativeUrl）"
      );
    }

    // ファイル名の照合

    if (
      String(file.Name ?? "") !== row.name
    ) {
      throw Error(
        "ファイル名不一致"
      );
    }

    // ファイルIDの照合

    const id = Number(
      item.Id ?? item.ID
    );

    if (id !== row.id) {
      throw Error(
        `ファイルID不一致（CSV=${row.id} / 現在=${id}）`
      );
    }

    // ファイルサイズの照合

    const length = Number(file.Length);

    if (
      !Number.isSafeInteger(length) ||
      length < 0
    ) {
      throw Error(
        "現在のファイルサイズを確認できません"
      );
    }

    if (
      row.size !== null &&
      length !== row.size
    ) {
      throw Error(
        "ファイルサイズ不一致"
      );
    }

    // 最終更新日時の照合

    const modified = Date.parse(
      item.Modified ?? ""
    );

    if (
      !Number.isFinite(modified) ||
      Math.abs(
        modified - row.modified
      ) >= 1000
    ) {
      console.warn(
        "日時比較",
        {
          CSV: row.modifiedText,
          SharePoint: item.Modified
        }
      );

      throw Error(
        "最終更新日時不一致"
      );
    }

    return {
      modified,
      length
    };
  }

  // ---------- RequestDigest ----------

  let digest = "";
  let digestUntil = 0;

  async function getDigest() {
    if (
      digest &&
      Date.now() < digestUntil
    ) {
      return digest;
    }

    const r = await fetch(
      site + "/_api/contextinfo",
      {
        method: "POST",
        credentials: "same-origin",
        headers: {
          Accept: accept
        }
      }
    );

    if (!r.ok) {
      throw Error(
        `RequestDigest取得失敗 HTTP ${r.status}`
      );
    }

    const info =
      (await r.json())
        .d?.GetContextWebInformation;

    if (!info?.FormDigestValue) {
      throw Error(
        "RequestDigestを読み取れません"
      );
    }

    digest = info.FormDigestValue;

    digestUntil =
      Date.now() +
      Math.max(
        60,
        Number(
          info.FormDigestTimeoutSeconds ||
          1800
        ) - 120
      ) * 1000;

    return digest;
  }

  // ---------- ごみ箱への移動 ----------

  async function recycle(path) {
    // 削除要求は自動再試行しない

    const r = await fetch(
      apiForFile(path) + "/recycle()",
      {
        method: "POST",
        credentials: "same-origin",
        headers: {
          Accept: accept,
          "X-RequestDigest":
            await getDigest()
        }
      }
    );

    if (!r.ok) {
      throw Error(
        `ごみ箱移動API HTTP ${r.status}: ` +
        (await r.text()).slice(0, 150)
      );
    }
  }

  // ---------- 操作パネル ----------

  document.getElementById(
    "sp-csv-recycle-v3"
  )?.remove();

  const panel =
    document.createElement("section");

  panel.id = "sp-csv-recycle-v3";

  panel.style.cssText = [
    "position:fixed",
    "top:12px",
    "right:12px",
    "width:min(550px,92vw)",
    "max-height:86vh",
    "overflow:auto",
    "z-index:2147483647",
    "background:#fff",
    "color:#111",
    "border:2px solid #b33",
    "border-radius:10px",
    "padding:16px",
    "box-shadow:0 4px 20px #0005",
    "font:14px/1.6 sans-serif"
  ].join(";");

  panel.innerHTML = `
    <strong>
      CSVから選んだファイル本体をごみ箱へ移動
    </strong>

    <p>
      最初は最大${MAX_PER_RUN}件まで実行します。
    </p>

    <input
      data-file
      type="file"
      accept=".csv,text/csv"
      style="width:100%"
    >

    <p data-status>
      CSVを選択してください
    </p>

    <button data-check>
      ① 削除前の照合（削除なし）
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

    <p style="font-size:12px;color:#900">
      ファイル本体と過去バージョンを含めて
      ごみ箱へ移動します。
    </p>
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

  const show = s => {
    ui.status.textContent = s;
    console.log(s);
  };

  let plan = [];
  let busy = false;
  let stopping = false;

  ui.log.onclick = saveLog;

  ui.file.onchange = () => {
    plan = [];
    report = [];

    ui.del.disabled = true;
    ui.log.disabled = true;

    show(
      "CSV変更：事前確認をやり直してください"
    );
  };

  ui.stop.onclick = () => {
    stopping = true;
    ui.stop.disabled = true;

    show(
      "停止要求を受け付けました。通信中の1件の後に停止します"
    );
  };

  // ---------- 事前確認 ----------

  ui.check.onclick = async () => {
    if (busy) return;

    if (!ui.file.files.length) {
      alert(
        "CSVを選択してください"
      );
      return;
    }

    busy = true;
    stopping = false;

    plan = [];
    report = [];

    ui.check.disabled = true;
    ui.file.disabled = true;
    ui.del.disabled = true;
    ui.log.disabled = true;

    try {
      const csv = parseCsv(
        await ui.file.files[0].text()
      );

      const head = csv.shift();

      if (!head) {
        throw Error(
          "CSVに見出し行がありません"
        );
      }

      const col = name =>
        head.indexOf(name);

      const idIndex =
        col("ファイルID") >= 0
          ? col("ファイルID")
          : col("ID");

      const nameIndex =
        col("ファイル名");

      const pathIndex =
        col("ファイルパス");

      const modifiedIndex =
        col("最終更新日時");

      const sizeIndex =
        col("サイズ_バイト");

      const libIndex =
        col("ライブラリ名");

      if (
        [
          idIndex,
          nameIndex,
          pathIndex,
          modifiedIndex
        ].some(x => x < 0)
      ) {
        throw Error(
          "必須列：ファイルID（またはID）・" +
          "ファイル名・ファイルパス・" +
          "最終更新日時"
        );
      }

      const seen = new Set();
      const targets = [];

      for (const r of csv) {
        const path = String(
          r[pathIndex] ?? ""
        ).trim();

        const name = String(
          r[nameIndex] ?? ""
        );

        if (!path && !name) {
          continue;
        }

        const idText = String(
          r[idIndex] ?? ""
        ).trim();

        const id = Number(idText);

        const modifiedText = String(
          r[modifiedIndex] ?? ""
        ).trim();

        const modified =
          timeMs(modifiedText);

        const sizeText =
          sizeIndex < 0
            ? ""
            : String(
                r[sizeIndex] ?? ""
              ).trim();

        const size =
          sizeText === ""
            ? null
            : Number(sizeText);

        const lib =
          libIndex < 0
            ? ""
            : String(
                r[libIndex] ?? ""
              );

        if (
          !path.startsWith("/") ||
          !path.toLowerCase().startsWith(
            sitePrefix
          ) ||
          !name ||
          !/^\d+$/.test(idText) ||
          !Number.isSafeInteger(id) ||
          id <= 0 ||
          !Number.isFinite(modified) ||
          (
            size !== null &&
            (
              !Number.isSafeInteger(size) ||
              size < 0
            )
          )
        ) {
          throw Error(
            "CSVのパス・ID・日時・サイズの形式が不正: " +
            (name || path)
          );
        }

        // SharePointのシステム用フォルダーを除外

        if (
          /\/(Forms|SitePages)\//i.test(path)
        ) {
          throw Error(
            "安全上、システム用フォルダーは対象外: " +
            path
          );
        }

        if (seen.has(path)) {
          throw Error(
            "ファイルパスが重複: " +
            path
          );
        }

        seen.add(path);

        targets.push({
          path,
          name,
          id,
          modified,
          modifiedText,
          size,
          lib
        });
      }

      if (!targets.length) {
        throw Error(
          "CSVに削除対象がありません"
        );
      }

      show(
        `事前確認を開始：${targets.length}件`
      );

      for (
        let i = 0;
        i < targets.length;
        i++
      ) {
        if (stopping) break;

        const row = targets[i];

        try {
          const snapshot = verify(
            await getLive(row.path),
            row
          );

          plan.push({
            ...row,
            snapshot
          });

          report.push([
            "確認済・未実行",
            row.lib,
            row.id,
            row.name,
            row.path,
            "照合OK（削除なし）"
          ]);

        } catch (e) {
          report.push([
            "対象外",
            row.lib,
            row.id,
            row.name,
            row.path,
            String(e.message)
          ]);

          console.warn(
            "照合失敗:",
            row.name,
            e.message
          );
        }

        if (
          (i + 1) % 10 === 0 ||
          i === targets.length - 1
        ) {
          show(
            `事前確認：${i + 1}/${targets.length}件、一致${plan.length}件`
          );
        }

        await sleep(100);
      }

      console.table(
        report.map(x => ({
          状態: x[0],
          名前: x[3],
          詳細: x[5]
        }))
      );

      ui.log.disabled = false;

      if (
        !stopping &&
        plan.length
      ) {
        ui.del.disabled = false;
      }

      show(
        `事前確認終了：一致${plan.length}件 / ` +
        `対象外${report.length - plan.length}件。` +
        `今回最大${Math.min(
          MAX_PER_RUN,
          plan.length
        )}件を移動可能`
      );

    } catch (e) {
      console.error(e);

      show(
        "事前確認エラー: " +
        e.message
      );

    } finally {
      busy = false;
      ui.check.disabled = false;
      ui.file.disabled = false;
      ui.stop.disabled = true;
    }
  };

  // ---------- ごみ箱への移動 ----------

  ui.del.onclick = async () => {
    if (
      busy ||
      !plan.length
    ) {
      return;
    }

    const targets =
      plan.slice(0, MAX_PER_RUN);

    const n = targets.length;

    const answer = prompt(
      "ファイル本体（過去バージョンを含む）を" +
      "ごみ箱に移動します。\n" +
      `今回の対象：${n}件\n\n` +
      "実行する場合のみ\n" +
      `「ごみ箱へ移動 ${n}」` +
      "と入力してください。"
    );

    if (
      answer !== `ごみ箱へ移動 ${n}`
    ) {
      show(
        "キャンセルしました。削除は実行していません"
      );
      return;
    }

    busy = true;
    stopping = false;

    ui.del.disabled = true;
    ui.check.disabled = true;
    ui.file.disabled = true;
    ui.stop.disabled = false;

    try {
      for (
        let i = 0;
        i < targets.length;
        i++
      ) {
        if (stopping) break;

        const row = targets[i];

        let result = "見送り";
        let detail = "";

        try {
          // 削除直前の再確認

          const current = verify(
            await getLive(row.path),
            row
          );

          if (
            current.modified !==
              row.snapshot.modified ||
            current.length !==
              row.snapshot.length
          ) {
            detail =
              "事前確認後に変更されたため見送り";

          } else {
            // ごみ箱へ移動

            await recycle(row.path);

            result =
              "移動要求成功";

            detail =
              "SharePointがごみ箱への移動要求を受理。" +
              "ごみ箱で結果を確認してください";
          }

        } catch (e) {
          result =
            "エラー・要確認";

          detail =
            String(e.message);

          console.warn(
            "移動失敗:",
            row.name,
            e
          );
        }

        const r = report.find(
          x => x[4] === row.path
        );

        if (r) {
          r[0] = result;
          r[5] = detail;

        } else {
          report.push([
            result,
            row.lib,
            row.id,
            row.name,
            row.path,
            detail
          ]);
        }

        ui.log.disabled = false;

        show(
          `移動処理：${i + 1}/${n}件 / ` +
          `${result} / ${row.name}`
        );

        await sleep(WAIT_MS);
      }

      show(
        "終了。結果CSVを保存し、" +
        "SharePointのごみ箱を確認してください" +
        (stopping ? "（途中停止）" : "")
      );

    } finally {
      busy = false;

      ui.file.disabled = false;
      ui.check.disabled = false;
      ui.stop.disabled = true;
      ui.del.disabled = true;

      if (report.length) {
        saveLog();
      }
    }
  };

  show(
    "CSVを選択し、まず①で事前確認してください"
  );
})();
