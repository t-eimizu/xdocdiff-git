# xdocdiff-git

> **English** follows below. **日本語の説明は [後半](#japanese) にあります。**

<a id="english"></a>

## English

xdocdiff-git is a tool for TortoiseGit that extracts text from documents such as Word, Excel, PowerPoint and PDF files, so that you can compare the text of a document before and after a commit.

It is a TortoiseGit rewrite based on [xdocdiff](https://freemind.s57.xrea.com/xdocdiff/index.html) for TortoiseSVN (2005 (C) S.Kohno).
Text is extracted with [xdoc2txt](https://ebstudio.info/home/xdoc2txt.html) by hishida.

### How it works

1. TortoiseGit runs `xdocdiff-git.exe %base %mine %bname %yname`.
2. The two files being compared are copied to `%TEMP%\xdocdiff-git\<date-time-PID>\` and converted to text with xdoc2txt.exe.
3. The converted text files are compared with the diff tool configured in TortoiseGit (for example, WinMerge).
4. When the diff tool closes, the temporary files are deleted.

The diff tool is chosen in this order:

1. `DiffTool` in `xdocdiff-git.ini`
2. TortoiseGit's "Settings → Diff Viewer → External" setting (`HKCU\Software\TortoiseGit\Diff`)
3. TortoiseGitMerge.exe (when the setting above is "TortoiseGitMerge")

### Main differences from xdocdiff (TortoiseSVN version)

| Item | xdocdiff (SVN) | xdocdiff-git |
|---|---|---|
| Diff tool setting read from | `HKCU\Software\TortoiseSVN\Diff` | `HKCU\Software\TortoiseGit\Diff` |
| Built-in diff tool | TortoiseMerge.exe | TortoiseGitMerge.exe (`HKLM\SOFTWARE\TortoiseGit\TMergePath`) |
| Special handling of `.svn-base` | Yes | No (TortoiseGit's temporary files keep their extension) |
| Character encoding | ANSI API | Unicode API (supports Japanese and long file names) |
| Output text | Shift_JIS | UTF-8 (with BOM); numeric character references are decoded |
| xdoc2txt | 1.x | 2.x recommended (Unicode, 64-bit); 1.x also works |
| Temporary files | Deleted at reboot (needs administrator rights) | Deleted when the diff tool closes; leftovers are deleted on a later run after 24 hours |
| Effect on the working tree | None | None (conversion always happens in a temporary folder) |
| Added / deleted files | Not supported | The missing side is compared as empty text |
| Display names | File names | TortoiseGit's `%bname` / `%yname` (includes revision information) |
| Settings file | None | `xdocdiff-git.ini` (optional) |

### Download

1. Open the [Releases page](https://github.com/t-eimizu/xdocdiff-git/releases/latest) and download the zip for your Windows:
   - `xdocdiff-git-<version>-x64.zip` … 64-bit Windows (recommended)
   - `xdocdiff-git-<version>-x86.zip` … 32-bit Windows
2. Unblock the downloaded zip before extracting it: right-click it → "Properties" → check "Unblock" → "OK".
   You can also do this in PowerShell:

   ```powershell
   Unblock-File .\xdocdiff-git-1.0.0-x64.zip
   ```

   If you skip this, Windows may refuse to run `register-tortoisegit.ps1` because it was downloaded from the internet.
3. Extract the zip. It contains `xdocdiff-git.exe`, `register-tortoisegit.ps1`, `xdocdiff-git.ini.sample`, `README.md` and `LICENSE`.
4. Download xdoc2txt 2.x separately from the [official site](https://ebstudio.info/home/xdoc2txt.html) (it is not included in the zip).

Then follow [Installation](#installation).
You don't need to build xdocdiff-git yourself unless you want to change it.

### Building from source (optional)

You need Visual Studio 2022 (or Build Tools 2022) with "Desktop development with C++".

```bat
build.bat              rem Release / x64
build.bat Release x86  rem 32-bit build
```

You can also open `xdocdiff-git.sln` in Visual Studio and build it there.
The output is `bin\<Platform>\<Configuration>\xdocdiff-git.exe`.
The VC++ runtime is linked statically, so no redistributable package is needed.

<a id="installation"></a>

### Installation

1. Create `C:\Program Files\xdocdiff-git\` (administrator rights required) and put these files in it:
   - `xdocdiff-git.exe` (from the downloaded zip, or from `bin\x64\Release\` if you built it yourself)
   - `xdoc2txt.exe` and `xdoc2txt.txt` from [xdoc2txt](https://ebstudio.info/home/xdoc2txt.html) 2.x (the 64-bit version is recommended)

   xdoc2txt 2.x requires the "Visual C++ 2015-2019 Redistributable" (see xdoc2txt.txt).
   xdoc2txt 1.x (the version bundled with the old xdocdiff) also works, but 2.x is recommended:
   with 1.x, text in .xlsx files made by applications other than Excel can be garbled or missing,
   and large files take a very long time to convert.

2. Register xdocdiff-git with TortoiseGit by running the following in PowerShell, in the folder where you extracted the zip
   (this changes the current user's settings only):

   ```powershell
   .\register-tortoisegit.ps1
   # If you installed it somewhere else
   .\register-tortoisegit.ps1 -ExePath 'D:\tools\xdocdiff\xdocdiff-git.exe'
   # To register only some extensions
   .\register-tortoisegit.ps1 -Extensions .docx,.xlsx,.pptx,.pdf
   ```

   If PowerShell says that running scripts is disabled on this system, run it this way instead
   (this allows the script for this one run only and does not change your execution policy):

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\register-tortoisegit.ps1
   ```

   To register it by hand, add the following for each extension in TortoiseGit's "Settings → Diff Viewer → Advanced...":

   ```
   "C:\Program Files\xdocdiff-git\xdocdiff-git.exe" %base %mine %bname %yname
   ```

   > Registering replaces TortoiseGit's standard scripts for `.doc` / `.xls` / `.ppt` (which use Office's own compare feature).
   > To undo it, run `.\register-tortoisegit.ps1 -Uninstall`; the previous values are restored.

### Settings (optional)

Copy `xdocdiff-git.ini.sample` to `xdocdiff-git.ini` in the same folder as the exe, then edit it.

| Key | Meaning |
|---|---|
| `DiffTool` | Command line of the diff tool. You can use `%base %mine %bname %yname %fname` |
| `Xdoc2txt` | Path of xdoc2txt.exe |
| `Xdoc2txtOptions` | Extra options for xdoc2txt.exe (for example `-x`, `-p`) |
| `ConvertTimeout` | Conversion timeout in seconds (default 600) |
| `KeepTemp` | `1` keeps the temporary files |
| `Debug` | `1` shows the command before starting the diff tool (the `/debug` argument does the same) |

### Supported formats

The formats supported by xdoc2txt (detected by file extension):

.doc .docx .docm / .xls .xlsx .xlsm / .ppt .pptx .pptm / .pdf / .rtf /
.sxw .sxc .sxi .sxd .odt .ods .odp .odg / Ichitaro (.jaw .jtw .jbw .juw .jfw .jvw .jtd .jtt) /
OASYS (.oas .oa2 .oa3) / .bun / Lotus 1-2-3 (.wj2 .wj3 .wk3 .wk4 .123) / .wri / .mht / .eml

### Notes

- Extracted text is written as UTF-8 with BOM. With xdoc2txt 2.x, `-8` (UTF-8 output) is added automatically,
  so characters outside Shift_JIS are kept. The xdoc2txt version is read from the exe's version information.
- Numeric character references in xdoc2txt's output (such as `&#12503;`) are converted back to characters.
  This is needed because xdoc2txt 1.x outputs Japanese text in .xlsx files made by tools such as openpyxl as numeric character references.
- Output files are named `<original name>_xlsx.txt`. With a name like `.xlsx.txt`, WinMerge's
  CompareMSExcelFiles plugin would be applied again to the extracted text.
- Excel cell display formats are not applied (this is how xdoc2txt works). Dates and times appear as serial values such as
  `45764.533692129633`, and numbers formatted like `#,##0.0` appear without thousands separators. Cells entered as text appear as they are.
- The two files are converted in parallel (for an Excel file with tens of thousands of rows: under 1 second with xdoc2txt 2.21, about 1 minute with 1.35).
- If the diff tool exits right away (for example, a single-instance tool that hands the files to an existing window),
  the temporary files are kept so that they don't disappear during the comparison; they are deleted on a later run after 24 hours.
- If you redistribute xdoc2txt.exe, follow the terms of use in xdoc2txt.txt.

### Acknowledgments

xdocdiff-git is made possible by the following software and their authors. We are sincerely grateful to them.

- **S.Kohno** — author of [xdocdiff](https://freemind.s57.xrea.com/xdocdiff/index.html) (for TortoiseSVN) and
  [xdocdiffPlugin](https://freemind.s57.xrea.com/xdocdiffPlugin/) (a WinMerge plugin).
  The idea behind this software, "convert documents to text, then compare them with the diff tool you already use",
  and its basic flow come from these tools.
- **hishida** — author of [xdoc2txt](https://ebstudio.info/home/xdoc2txt.html), which extracts text from documents.
  This software would not have been possible without xdoc2txt and its support for so many formats, including
  Word, Excel, PowerPoint, PDF and Ichitaro. We are also grateful that it is still being developed.

### License

xdocdiff-git is released under the [BSD 3-Clause License](LICENSE).

xdoc2txt is not included in this repository. It is separate software by hishida with its own terms of use;
download it from the [official site](https://ebstudio.info/home/xdoc2txt.html) and follow the terms in its xdoc2txt.txt.

---

<a id="japanese"></a>

## 日本語

TortoiseGit と連携して、Word / Excel / PowerPoint / PDF などの文書ファイルからテキストを抽出し、
コミット前後の差分を比較するためのツールです。

TortoiseSVN 用の [xdocdiff](https://freemind.s57.xrea.com/xdocdiff/index.html)（2005 (C) S.Kohno）を参考に、TortoiseGit 向けに作り直したものです。
テキスト抽出には [xdoc2txt](https://ebstudio.info/home/xdoc2txt.html)（hishida 氏作）を使用します。

### 動作の流れ

1. TortoiseGit から `xdocdiff-git.exe %base %mine %bname %yname` として呼び出される
2. 比較元・比較先のファイルを `%TEMP%\xdocdiff-git\<日時-PID>\` にコピーし、xdoc2txt.exe でテキストに変換
3. TortoiseGit で設定されている差分ツール（WinMerge など）で、変換したテキスト同士を比較
4. 差分ツールが終了したら一時ファイルを削除

差分ツールは次の優先順で決まります。

1. `xdocdiff-git.ini` の `DiffTool`
2. TortoiseGit の「設定 → 差分ビューア → 外部」の設定（`HKCU\Software\TortoiseGit\Diff`）
3. TortoiseGitMerge.exe（上記が「内蔵」のとき）

### xdocdiff (TortoiseSVN 版) からの主な変更点

| 項目 | xdocdiff (SVN) | xdocdiff-git |
|---|---|---|
| 差分ツール設定の参照先 | `HKCU\Software\TortoiseSVN\Diff` | `HKCU\Software\TortoiseGit\Diff` |
| 内蔵差分ツール | TortoiseMerge.exe | TortoiseGitMerge.exe（`HKLM\SOFTWARE\TortoiseGit\TMergePath`） |
| `.svn-base` の特別扱い | あり | なし（TortoiseGit の一時ファイルは拡張子を保持しているため） |
| 文字コード | ANSI API | Unicode API（日本語・長いファイル名に対応） |
| 出力テキスト | Shift_JIS | UTF-8（BOM 付き）、数値文字参照を復元 |
| xdoc2txt | 1.x | 2.x 推奨（Unicode 版・64bit 版）。1.x も可 |
| 一時ファイル | 再起動時に削除（要管理者権限） | 差分ツール終了後に削除。残ったものは 24 時間後に次回起動時に削除 |
| 作業コピーへの影響 | なし | なし（変換は常に一時フォルダで行う） |
| 追加／削除されたファイル | 未対応 | 存在しない側を空のテキストとして比較 |
| 表示名 | ファイル名 | TortoiseGit の `%bname` / `%yname`（リビジョン情報入り） |
| 設定ファイル | なし | `xdocdiff-git.ini`（任意） |

### ダウンロード

1. [リリースページ](https://github.com/t-eimizu/xdocdiff-git/releases/latest) を開き、お使いの Windows に合った zip をダウンロードします。
   - `xdocdiff-git-<バージョン>-x64.zip` … 64bit 版 Windows（推奨）
   - `xdocdiff-git-<バージョン>-x86.zip` … 32bit 版 Windows
2. 展開する前に、ダウンロードした zip のブロックを解除します。zip を右クリック →「プロパティ」→「許可する」にチェック →「OK」。
   PowerShell で次のように実行しても同じです。

   ```powershell
   Unblock-File .\xdocdiff-git-1.0.0-x64.zip
   ```

   解除しないと、インターネットから入手したファイルとして `register-tortoisegit.ps1` の実行が拒否されることがあります。
3. zip を展開します。`xdocdiff-git.exe`、`register-tortoisegit.ps1`、`xdocdiff-git.ini.sample`、`README.md`、`LICENSE` が入っています。
4. xdoc2txt 2.x は zip に含まれていないので、[公式サイト](https://ebstudio.info/home/xdoc2txt.html) から別途入手します。

続けて [インストール](#install-ja) の手順に進んでください。
プログラムを変更する場合を除き、自分でビルドする必要はありません。

### ソースからのビルド（任意）

Visual Studio 2022（または Build Tools 2022）の「C++ によるデスクトップ開発」が必要です。

```bat
build.bat              rem Release / x64
build.bat Release x86  rem 32bit 版
```

または `xdocdiff-git.sln` を Visual Studio で開いてビルドします。
出力先は `bin\<Platform>\<Configuration>\xdocdiff-git.exe` です。
VC++ ランタイムは静的リンクしているので、再頒布パッケージは不要です。

<a id="install-ja"></a>

### インストール

1. `C:\Program Files\xdocdiff-git\` を作り（管理者権限が必要）、次のファイルを置きます。
   - `xdocdiff-git.exe`（ダウンロードした zip のもの。自分でビルドした場合は `bin\x64\Release\` のもの）
   - `xdoc2txt.exe` と `xdoc2txt.txt` … [xdoc2txt](https://ebstudio.info/home/xdoc2txt.html) 2.x（64bit 版推奨）

   xdoc2txt 2.x は「Visual C++ 2015-2019 再頒布可能パッケージ」が必要です（xdoc2txt.txt 参照）。
   xdoc2txt 1.x（旧 xdocdiff 同梱版）でも動きますが、Excel 以外で作られた .xlsx で文字化けや
   セル値の欠落が起き、大きなファイルでは変換に非常に時間がかかるため、2.x を推奨します。

2. TortoiseGit に登録します。zip を展開したフォルダで、PowerShell から次を実行してください（現在のユーザーの設定のみ変更）。

   ```powershell
   .\register-tortoisegit.ps1
   # インストール先が違う場合
   .\register-tortoisegit.ps1 -ExePath 'D:\tools\xdocdiff\xdocdiff-git.exe'
   # 拡張子を絞る場合
   .\register-tortoisegit.ps1 -Extensions .docx,.xlsx,.pptx,.pdf
   ```

   「このシステムではスクリプトの実行が無効になっている」と表示される場合は、次のように実行してください
   （この1回だけスクリプトの実行を許可するもので、実行ポリシーの設定は変更しません）。

   ```powershell
   powershell -ExecutionPolicy Bypass -File .\register-tortoisegit.ps1
   ```

   手動で登録する場合は、TortoiseGit の「設定 → 差分ビューア → 詳細...」で拡張子ごとに次を追加します。

   ```
   "C:\Program Files\xdocdiff-git\xdocdiff-git.exe" %base %mine %bname %yname
   ```

   > 登録すると、TortoiseGit 標準の `.doc` / `.xls` / `.ppt` 用スクリプト（Office の比較機能を使うもの）を置き換えます。
   > 元に戻すには `.\register-tortoisegit.ps1 -Uninstall` を実行してください（登録前の値に戻ります）。

### 設定（任意）

`xdocdiff-git.ini.sample` を `xdocdiff-git.ini` という名前で exe と同じフォルダにコピーして編集します。

| キー | 内容 |
|---|---|
| `DiffTool` | 差分ツールのコマンドライン。`%base %mine %bname %yname %fname` が使えます |
| `Xdoc2txt` | xdoc2txt.exe のパス |
| `Xdoc2txtOptions` | xdoc2txt.exe への追加オプション（例: `-x`, `-p`） |
| `ConvertTimeout` | 変換のタイムアウト秒数（既定 600） |
| `KeepTemp` | `1` で一時ファイルを残す |
| `Debug` | `1` で差分ツール起動前に実行コマンドを表示（引数 `/debug` でも可） |

### 対応形式

xdoc2txt が対応する形式です（拡張子で判別）。

.doc .docx .docm / .xls .xlsx .xlsm / .ppt .pptx .pptm / .pdf / .rtf /
.sxw .sxc .sxi .sxd .odt .ods .odp .odg / 一太郎 (.jaw .jtw .jbw .juw .jfw .jvw .jtd .jtt) /
OASYS (.oas .oa2 .oa3) / .bun / Lotus 123 (.wj2 .wj3 .wk3 .wk4 .123) / .wri / .mht / .eml

### 注意事項

- 抽出したテキストは UTF-8（BOM 付き）で出力します。xdoc2txt 2.x では自動的に `-8`（UTF-8 出力）を
  指定するので、Shift_JIS にない文字も失われません（バージョンは exe のバージョン情報で判定）。
- xdoc2txt の出力に含まれる数値文字参照（`&#12503;` など）は元の文字に戻します。
  xdoc2txt 1.x は、openpyxl などで作られた .xlsx の日本語を数値文字参照のまま出力するためです。
- 出力ファイル名は `<元の名前>_xlsx.txt` の形式です（`.xlsx.txt` にすると WinMerge の
  CompareMSExcelFiles プラグインが抽出済みのテキストに再適用されてしまうため）。
- Excel のセルの表示書式は反映されません（xdoc2txt の仕様）。日付・時刻は `45764.533692129633` のような
  シリアル値、`#,##0.0` などの数値は桁区切りなしの値で出力されます。文字列として入力されたセルはそのまま出力されます。
- 比較元と比較先は並列に変換します（数万行の Excel で、xdoc2txt 2.21 なら 1 秒未満、1.35 では 1 分程度）。
- 差分ツールがすぐに終了する場合（既存ウィンドウにファイルを渡すシングルインスタンス動作など）は、
  比較中にファイルが消えないよう一時ファイルを残し、24 時間経過後の次回起動時に削除します。
- xdoc2txt.exe を再配布する場合は、xdoc2txt.txt の利用条件に従ってください。

### 謝辞

xdocdiff-git は、次のソフトウェアとその作者の方々のおかげで成り立っています。心より感謝いたします。

- **S.Kohno 氏** — [xdocdiff](https://freemind.s57.xrea.com/xdocdiff/index.html)（TortoiseSVN 用）と
  [xdocdiffPlugin](https://freemind.s57.xrea.com/xdocdiffPlugin/)（WinMerge 用プラグイン）の作者です。
  「文書をテキストに変換してから、使い慣れた差分ツールで比較する」という本ソフトウェアの実装アイデアと
  基本的な処理の流れは、これらのツールをもとにしています。
- **hishida 氏** — 文書からテキストを抽出する [xdoc2txt](https://ebstudio.info/home/xdoc2txt.html) の作者です。
  Word / Excel / PowerPoint / PDF / 一太郎など多様な形式に対応した xdoc2txt がなければ、
  本ソフトウェアは実現できませんでした。現在も開発を続けてくださっていることに感謝いたします。

### ライセンス

xdocdiff-git は [BSD 3-Clause License](LICENSE) で公開しています。

xdoc2txt はこのリポジトリに含まれていません。hishida 氏による別のソフトウェアで、独自の利用条件があります。
[公式サイト](https://ebstudio.info/home/xdoc2txt.html) から入手し、同梱の xdoc2txt.txt の利用条件に従ってください。
