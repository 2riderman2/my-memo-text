(async () => {

    // =====================================
    // 設定
    // =====================================

    // 取得対象の拡張子
    const EXTENSIONS = [".txt", ".json"];

    // サブフォルダ内も取得する場合は true
    const INCLUDE_SUBFOLDERS = false;

    // =====================================
    // メイン処理
    // =====================================

    try {

        const input = prompt(
            "取得対象のフォルダのURLを入力してください"
        );

        if (!input) return;

        const url = new URL(input.trim());
        const origin = location.origin;

        if (url.origin !== origin) {
            throw new Error(
                "対象フォルダと同じホストのSharePoint画面で実行してください"
            );
        }

        // API共通処理
        async function getJson(api) {

            const target = new URL(api, origin);

            if (target.origin !== origin) {
                throw new Error("異なるホストへの通信を中止しました");
            }

            const res = await fetch(target.href, {
                method: "GET",
                credentials: "same-origin",
                headers: {
                    "Accept": "application/json"
                }
            });

            if (!res.ok) {
                throw new Error(
                    `HTTP ${res.status}\n${await res.text()}`
                );
            }

            return await res.json();
        }

        // フォルダURLをAPI用に変換
        const bytes = new TextEncoder().encode(url.href);

        const token = "u!" + btoa(
            Array.from(
                bytes,
                b => String.fromCharCode(b)
            ).join("")
        )
            .replace(/=+$/, "")
            .replace(/\//g, "_")
            .replace(/\+/g, "-");

        // フォルダのIDを取得
        const folder = await getJson(
            `${origin}/_api/v2.0/shares/${token}/driveItem`
        );

        if (!folder.folder) {
            throw new Error(
                "指定されたURLはフォルダではありません"
            );
        }

        const driveId = folder.parentReference?.driveId;
        const folderId = folder.id;

        if (!driveId || !folderId) {
            throw new Error(
                "フォルダのIDを取得できませんでした"
            );
        }

        console.log("対象フォルダ：", folder.name);
        console.log("Drive ID：", driveId);
        console.log("Folder ID：", folderId);
        console.log("ファイル情報を取得しています...");

        const results = [];
        const details = [];
        const visited = new Set();

        // =====================================
        // フォルダ内のファイルを取得
        // =====================================

        async function scanFolder(
            currentDriveId,
            currentFolderId
        ) {

            const key = currentDriveId + "/" + currentFolderId;

            if (visited.has(key)) return;

            visited.add(key);

            let api =
                `${origin}/_api/v2.0/drives/` +
                `${currentDriveId}/items/` +
                `${currentFolderId}/children` +
                `?$select=id,name,file,folder,size,parentReference` +
                `&$top=200`;

            while (api) {

                const data = await getJson(api);

                if (!Array.isArray(data.value)) {
                    throw new Error("ファイル一覧の取得形式が不正です");
                }

                for (const item of data.value) {

                    const itemDriveId =
                        item.parentReference?.driveId ||
                        currentDriveId;

                    // サブフォルダ
                    if (item.folder) {

                        if (INCLUDE_SUBFOLDERS) {

                            await scanFolder(
                                itemDriveId,
                                item.id
                            );
                        }

                        continue;
                    }

                    if (!item.file) continue;

                    // 拡張子の確認
                    const name = item.name.toLowerCase();

                    if (
                        EXTENSIONS.length > 0 &&
                        !EXTENSIONS.some(
                            ext => name.endsWith(ext)
                        )
                    ) {
                        continue;
                    }

                    // LiveData用URL
                    const spItemUrl =
                        `${origin}/_api/v2.0/drives/` +
                        `${itemDriveId}/items/${item.id}`;

                    results.push({
                        spItemUrl: spItemUrl,
                        fileName: item.name
                    });

                    details.push({
                        "ファイル名": item.name,
                        "Drive ID": itemDriveId,
                        "Item ID": item.id,
                        "容量(MB)": (
                            Number(item.size || 0) / 1000000
                        ).toFixed(2)
                    });
                }

                // 200件を超える場合も続けて取得
                api = data["@odata.nextLink"] || null;
            }
        }

        await scanFolder(driveId, folderId);

        // ファイル名順に並べ替え
        results.sort(
            (a, b) => a.fileName.localeCompare(
                b.fileName,
                "ja",
                { numeric: true }
            )
        );

        details.sort(
            (a, b) => a["ファイル名"].localeCompare(
                b["ファイル名"],
                "ja",
                { numeric: true }
            )
        );

        // =====================================
        // 結果出力
        // =====================================

        console.table(details);

        console.log(
            "取得ファイル数：" + results.length + "件"
        );

        const json = JSON.stringify(
            results,
            null,
            2
        ).replace(/</g, "\\u003c");

        console.log("▼ HTML貼り付け用JSON");
        console.log(json);

        // LiveDataの上限確認
        if (results.length > 32) {

            console.warn(
                "32ファイルを超えています。" +
                "HTMLの取得対象を分割してください。"
            );
        }

        if (results.length === 0) {
            console.warn("対象ファイルがありません");
            return;
        }

        // Edgeの開発者ツールのコピー機能
        if (typeof copy === "function") {

            copy(json);

            console.log(
                "HTML貼り付け用JSONを" +
                "クリップボードにコピーしました"
            );

        } else {

            console.log(
                "上記のJSONを手動でコピーしてください"
            );
        }

        console.log("取得完了");

    } catch (e) {

        console.error("取得失敗：", e.message);
    }

})();
