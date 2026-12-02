// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// Converter.h : xdoc2txt.exe を使って文書ファイルをテキストに変換する

#pragma once

#include "Config.h"

#include <string>

namespace xdd {

/// xdoc2txt.exe を探す。見つからなければ空文字列
/// 探索順: 設定ファイルの Xdoc2txt → exe と同じフォルダ → PATH → Program Files\xdocdiff
std::wstring FindXdoc2txt(const Config& config, const std::wstring& exeDir);

/// xdoc2txt.exe に渡すオプションを決める。
/// xdoc2txt 2.x 以降（Unicode 版）で、出力の文字コード指定 (-s -j -e -u -8) がなければ
/// -8 (UTF-8) を付け加える。1.x は Shift_JIS 固定なのでそのまま。
std::wstring MakeXdoc2txtOptions(const std::wstring& xdoc2txt, const std::wstring& userOptions);

/// 文書ファイルをテキストに変換する
/// @param xdoc2txt   xdoc2txt.exe のパス
/// @param options    xdoc2txt.exe への追加オプション
/// @param srcPath    変換元ファイル（存在しない・空ファイルの場合は空のテキストを作る）
/// @param workDir    作業用ディレクトリ（このディレクトリ内に出力する）
/// @param timeoutMs  変換のタイムアウト（ミリ秒）
/// @param textPath   [out] 変換後のテキストファイルのパス（workDir\<元のファイル名>.txt）
/// @param error      [out] 失敗時のエラーメッセージ
bool ConvertToText(const std::wstring& xdoc2txt, const std::wstring& options, const std::wstring& srcPath,
	const std::wstring& workDir, unsigned long timeoutMs, std::wstring& textPath, std::wstring& error);

} // namespace xdd
