
(async () => {
  const path = prompt(
    "CSVの「ファイルパス」を1件貼り付けてください"
  );

  if (!path) return;

  const match = location.pathname.match(
    /^\/(sites|teams)\/[^/]+/i
  );

  if (!match) {
    console.error("SharePointサイト内で実行してください");
    return;
  }

  const site = location.origin + match[0];

  const url =
    site +
    "/_api/web/GetFileByServerRelativePath(decodedurl='" +
    encodeURIComponent(path.replace(/'/g, "''")) +
    "')?$expand=ListItemAllFields";

  const response = await fetch(url, {
    credentials: "same-origin",
    headers: {
      Accept: "application/json;odata=verbose"
    }
  });

  if (!response.ok) {
    console.error("HTTPエラー:", response.status);
    return;
  }

  const file = (await response.json()).d;

  console.table([
    {
      項目: "CSVのファイルパス",
      値: path
    },
    {
      項目: "ListItemAllFields.FileRef",
      値: file.ListItemAllFields?.FileRef ?? "(取得なし)"
    },
    {
      項目: "ServerRelativeUrl",
      値: file.ServerRelativeUrl ?? "(取得なし)"
    },
    {
      項目: "ServerRelativePath.DecodedUrl",
      値: file.ServerRelativePath?.DecodedUrl ?? "(取得なし)"
    }
  ]);

  console.log(
    "FileRef一致:",
    file.ListItemAllFields?.FileRef === path
  );

  console.log(
    "ServerRelativeUrl一致:",
    file.ServerRelativeUrl === path
  );

  console.log(
    "DecodedUrl一致:",
    file.ServerRelativePath?.DecodedUrl === path
  );
})();
