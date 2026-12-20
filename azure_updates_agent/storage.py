"""作成した資料を Azure Blob Storage に保存する。

【学習ポイント】Blob Storage の構造
  ストレージアカウント（例: stazupdates1234）
   └ コンテナー（例: reports）        … フォルダのようなもの（最上位）
      └ BLOB（例: weekly/2026/Azure_Updates_20261207-20261213.pptx）
           … ファイル 1 つ分。名前に「/」を入れると、ポータル上ではフォルダのように表示される

【認証】
  DefaultAzureCredential を使うので、キー（アクセスキーや接続文字列）は不要です。
    手元の PC   … az login したアカウントで保存（Storage Blob Data Contributor ロールが必要）
    Azure 上    … Function App のマネージド ID で保存
"""

from __future__ import annotations

import logging
import os
from pathlib import Path

from azure.identity import DefaultAzureCredential
from azure.storage.blob import BlobServiceClient, ContentSettings

log = logging.getLogger(__name__)

# 拡張子ごとの Content-Type。ブラウザーからダウンロードしたときに、正しい種類のファイルとして扱われる。
CONTENT_TYPES = {
    ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
    ".json": "application/json; charset=utf-8",
}


def _account_url() -> str:
    """保存先のストレージアカウントの URL を環境変数から読む。"""
    url = os.environ.get("REPORT_STORAGE_ACCOUNT_URL")
    if not url:
        raise ValueError("REPORT_STORAGE_ACCOUNT_URL（例: https://<アカウント名>.blob.core.windows.net）が未設定です")
    return url


def upload_files(files: list[Path], prefix: str, container: str | None = None) -> list[str]:
    """ファイルを Blob Storage にアップロードし、保存した BLOB の URL のリストを返す。

    prefix: BLOB 名の前に付けるフォルダ部分（例: "weekly/2026"）
    同じ名前の BLOB が既にあれば上書きします（同じ期間を作り直した場合は、新しい内容に置き換わる）。
    """
    container = container or os.environ.get("REPORT_CONTAINER", "reports")
    credential = DefaultAzureCredential()
    urls: list[str] = []
    # with 文で使うと、処理が終わったときに通信の後片付けをしてくれる
    with BlobServiceClient(account_url=_account_url(), credential=credential) as service:
        container_client = service.get_container_client(container)
        for path in files:
            blob_name = f"{prefix.strip('/')}/{path.name}"
            content_type = CONTENT_TYPES.get(path.suffix.lower(), "application/octet-stream")
            # "rb" … バイナリの読み込みモード（pptx は文字ではなくバイナリのファイル）
            with path.open("rb") as f:
                blob = container_client.upload_blob(
                    name=blob_name,
                    data=f,
                    overwrite=True,
                    content_settings=ContentSettings(content_type=content_type),
                )
            log.info("Blob に保存しました: %s/%s", container, blob_name)
            urls.append(blob.url)
    return urls
