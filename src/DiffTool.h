// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// DiffTool.h : 差分ツールの決定と起動

#pragma once

#include "Config.h"

#include <string>

namespace xdd {

/// 差分ツールに渡す値（TortoiseGit のプレースホルダに対応）
struct DiffParams {
	std::wstring base;		///< %base  : 比較元のファイル
	std::wstring mine;		///< %mine  : 比較先のファイル
	std::wstring bname;		///< %bname : 比較元の表示名
	std::wstring yname;		///< %yname : 比較先の表示名
};

/// 使用する差分ツールのコマンドライン（プレースホルダ付き）を決める
/// 優先順: 設定ファイルの DiffTool → TortoiseGit の「差分ビューア」設定 → TortoiseGitMerge
/// @param selfExeName 自分自身の exe 名（自分を再帰的に呼び出す設定を避けるため）
bool ResolveDiffCommand(const Config& config, const std::wstring& selfExeName, std::wstring& command,
	std::wstring& error);

/// %base %mine %bname %yname %fname を置換したコマンドラインを返す
/// %base / %mine がどちらも含まれない場合は、末尾にファイルを追加する（TortoiseGit と同じ動作）
std::wstring ExpandDiffCommand(const std::wstring& command, const DiffParams& params);

/// コマンドを起動し、終了するまで待つ
/// @param elapsedMs [out] 起動から終了までの時間
bool RunAndWait(const std::wstring& commandLine, unsigned long long& elapsedMs, std::wstring& error);

} // namespace xdd
