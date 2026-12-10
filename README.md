(async () => {
    try {
        const input = prompt("CSVファイルのURLを入力してください");

        if (!input) return;

        const url = new URL(input.trim());

        if (url.origin !== location.origin) {
            throw new Error("CSVと同じホストのSharePoint画面で実行してください");
        }

        // URLをAPI用の形式に変換
        const bytes = new TextEncoder().encode(url.href);

        const token = "u!" + btoa(
            Array.from(bytes, b => String.fromCharCode(b)).join("")
        )
            .replace(/=+$/, "")
            .replace(/\//g, "_")
            .replace(/\+/g, "-");

        // ファイル情報を取得
        const api = location.origin
            + "/_api/v2.0/shares/"
            + token
            + "/driveItem?$select=id,name,parentReference,webUrl";

        const response = await fetch(api, {
            method: "GET",
            credentials: "same-origin",
            headers: {
                "Accept": "application/json"
            }
        });

        if (!response.ok) {
            throw new Error(
                "HTTP " + response.status
                + "\n" + await response.text()
            );
        }

        const data = await response.json();

        const driveId = data.parentReference?.driveId;
        const itemId = data.id;

        if (!driveId || !itemId) {
            throw new Error("IDを取得できませんでした");
        }

        const spItemUrl = location.origin
            + "/_api/v2.0/drives/"
            + driveId
            + "/items/"
            + itemId;

        console.log("ファイル名：", data.name);
        console.log("Drive ID：", driveId);
        console.log("Item ID：", itemId);
        console.log("spItemUrl：", spItemUrl);

        console.log("▼ HTML設定用JSON");

        console.log(JSON.stringify([
            {
                spItemUrl: spItemUrl,
                fileName: data.name
            }
        ], null, 2));

        console.log("取得完了");

    } catch (e) {
        console.error("取得失敗：", e.message);
    }
})();
