# PerfMeter — プロジェクトメモ

タスクマネージャーのパフォーマンス欄のような CPU・メモリ・GPU 使用率をグラフ付きで出す
トレイ常駐ウィジェット（ダーク角丸カード、ドロップシャドウ、右端ドラッグハンドル、端でリサイズ、
右クリックメニュー、トレイ常駐、タスクバー/Alt+Tab 非表示）。

- **SoundSwitcher には依存させない**（ユーザー指示 2026-12-05）。見た目の発想は SoundSwitcher
  由来だが、そのウィンドウや設定ファイルを読む処理は入れないこと。

## 出力先（重要）

- **実行ファイルの出力先: `C:\prg_exe\PerfMeter`**
- 配布物のビルド（このディレクトリで）:

  ```powershell
  powershell -ExecutionPolicy Bypass -File build-dist.ps1
  ```

  起動中の PerfMeter は WM_CLOSE で閉じてから上書きする。`-OutDir <path>` で出力先変更可。
- 出力構成: `PerfMeter.exe`（FD 単一ファイル）＋ `README.md`。ランチャーは無し
  （ランタイム未導入時は .NET の apphost が標準のダウンロード案内を出す）。

## 設計方針（メモリ最優先）

- **WPF/WinForms は使わない**。ウィンドウ・トレイ・メニューは生 Win32 (P/Invoke)、描画は
  System.Drawing (GDI+) のみ。`UseWindowsForms=true` は System.Drawing を参照するためだけ
  （WinForms のコードは読み込まれない）。常駐時のプライベート ワーキングセット 約 6MB、
  非表示時 約 1MB。ネイティブ C++ はこの PC に MSVC が無いため不採用。
- **レイヤード ウィンドウ** (`WS_EX_LAYERED` + `UpdateLayeredWindow`)。DIB セクションに GDI+ で
  直接描画（premultiplied BGRA）。静的レイヤー（影・カード・タイトル・グラフ下地）はサイズ/DPI
  変更時のみ作り、毎秒は memcpy → グラフ線・枠・数値だけ描く。
- 全ピクセル alpha≥2 で余白（影の部分）もクリック可能にしている。
- 文字: タイトル 18px / 値 14px（Meiryo UI、行送り 1.18em に詰めている）。最小サイズ 265×(行数依存)
  DIP は「メモリの値が切れずに入る幅」から決めている。保存サイズが最小未満なら最小に引き上げる。
- 非表示中はタイマー停止（計測も描画もしない）、起動 3 秒後と非表示時にワーキングセット圧縮。

## 計測ソース

- CPU: PDH `\Processor Information(_Total)\% Processor Utility`（タスクマネージャーと同じ）、
  クロック = `Processor Frequency × % Processor Performance / 100`。PDH 不可時は GetSystemTimes。
  カウンター名は `PdhAddEnglishCounterW`（日本語 OS でも英語名で指定）。
- メモリ: `GlobalMemoryStatusEx`、使用中 = TotalPhys − AvailPhys。
- GPU: gdi32 の D3DKMT。`D3DKMTEnumAdapters2` → `KMTQAITYPE_ADAPTERTYPE`(15) で
  Render 対応・非ソフトウェア・非 IDD のみ（Basic Render Driver・NPU を除外）→ 名前は
  `ADAPTERREGISTRYINFO`(8)（空なら `DRIVER_DESCRIPTION`(65)）。使用率はノード毎の
  `D3DKMTQueryStatistics(NODE)` の RunningTime（100ns 単位）差分 ÷ 経過時間の **最大値**。
  `D3DKMT_QUERYSTATISTICS` は x64 で 0x328 バイト、QueryResult@24、QueryNode.NodeId@0x320。
  温度は `ADAPTERPERFDATA`(62) の Temperature（0.1℃単位、0 なら非対応で非表示）。
  PDH の `\GPU Engine(*)\Utilization Percentage` と一致することを確認済み（2026-12-05）。

## 初回配置

保存位置が無いときはプライマリモニターの作業領域右上。設定は `%APPDATA%\PerfMeter\settings.ini`
（位置は物理 px、サイズは DIP）。

## デバッグ

```powershell
dotnet run -c Debug                                   # 直接起動
.\bin\Release\net8.0-windows\PerfMeter.exe --snapshot out.png 144 5
```

`--snapshot <png> [dpi] [秒]` は画面に出さずに実データで描画し PNG 保存して終了する
（画面ロック中でも見た目を確認できる。dpi を指定すると任意スケールで描画）。
クラッシュログ: `%TEMP%\PerfMeter_crash.txt`。

**注意（Claude アプリから起動した場合）**: Claude デスクトップアプリ（MSIX パッケージ）配下から
起動したプロセスは `%APPDATA%` が仮想化され、設定は
`%LOCALAPPDATA%\Packages\Claude_pzs8sxrjxfjjc\LocalCache\Roaming\PerfMeter\settings.ini` に書かれる
（ユーザーが普通に起動したときの設定とは別物）。ユーザー向けに起動するときは
`explorer.exe C:\prg_exe\PerfMeter\PerfMeter.exe` のようにエクスプローラー経由で起動する。
