# OfficeAssist v0.2.3

Excelへ取り込むセル範囲を事前に確認し、取り込み後は直近の結果からその場所へ戻れます。[OfficeAssist の README](https://github.com/KotorinChunChun/OfficeAssist/blob/v0.2.3/README.md)

## ダウンロード

Windows 11 x64 用の開発版です。OfficeAssist-0.2.3-setup.exe を選んでください。.NET 10 デスクトップランタイムを同梱しています。デスクトップ版 Excel は別途必要です。

## インストール・更新

インストーラーを実行します。旧版は通知領域で OfficeAssist を終了してから同じ場所へ上書きしてください。KotorinToys で開発版が表示される場合は一覧からも導入・更新できます。先行版 0.2.2.1 からの更新を隔離環境で確認しました。画像と表の設定ファイルは上書きしません。

## 署名と確認範囲

インストーラーは未署名です。SHA-256 は OfficeAssist-SHA256SUMS.txt と配布台帳 OfficeAssist-packages.json に掲載しています。外部アプリ固有のドラッグ形式やすべての Excel アドインとの組み合わせは確認していません。

## 主な変更

- 画像の重複配置や CSV・TSV の出力範囲を事前に表示します。
- 直近の取り込み件数を確認し、選択した出力先に移動できます。
- 検証結果から変換エラーの行と列に移動し、書式を修正できます。
- ファイルのコピーと貼り付け、外部アプリからのドロップに対応し、ドラッグ中の案内とプレビュー表示を改善しました。

## 関連リンク

[使い方](https://github.com/KotorinChunChun/OfficeAssist/blob/v0.2.3/docs/guide.md) ・ [不具合の報告](https://github.com/KotorinChunChun/OfficeAssist/issues) ・ [Microsoft Edgeでのダウンロード手順](https://github.com/KotorinChunChun/KotorinToys/blob/main/docs/github-release-download-edge.md)
