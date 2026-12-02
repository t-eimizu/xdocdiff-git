// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// Config.h : 設定ファイル (xdocdiff-git.ini) の読み込み

#pragma once

#include <string>

namespace xdd {

/// 設定ファイル名。exe と同じフォルダに置く（なくても動作する）
constexpr const wchar_t* kConfigFileName = L"xdocdiff-git.ini";

struct Config {
	/// 差分ツールのコマンドライン。空なら TortoiseGit の設定を使う
	std::wstring diffTool;

	/// xdoc2txt.exe のパス。空なら自動検索
	std::wstring xdoc2txtPath;

	/// xdoc2txt.exe に渡す追加オプション（例: "-x" や "-g=60"）
	std::wstring xdoc2txtOptions;

	/// テキスト変換のタイムアウト（秒）
	unsigned convertTimeoutSec = 600;

	/// 一時ファイルを削除せずに残す
	bool keepTemp = false;

	/// 差分ツール起動前に、実行内容をメッセージボックスで表示する
	bool debug = false;
};

/// 設定ファイルを読み込む。ファイルがなければ既定値を返す
/// 書式: [xdocdiff-git] セクションの key=value（UTF-8 / Shift_JIS）
Config LoadConfig(const std::wstring& iniPath);

} // namespace xdd
