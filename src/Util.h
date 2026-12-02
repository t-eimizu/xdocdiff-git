// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// Util.h : パス操作・レジストリ・メッセージ表示などの共通ユーティリティ
//
// 元になった xdocdiff (TortoiseSVN 版) : 2005 (C) S.Kohno

#pragma once

#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>
#include <string>

namespace xdd {

/// アプリケーション名（メッセージボックスのタイトル等に使用）
constexpr const wchar_t* kAppName = L"xdocdiff-git";

/// 実行中の exe のフルパスを返す
std::wstring GetModulePath();

/// パスのディレクトリ部分を返す（末尾の '\' は含まない）
std::wstring GetDirectoryName(const std::wstring& path);

/// パスのファイル名部分を返す
std::wstring GetFileName(const std::wstring& path);

/// 拡張子を小文字で返す（例: ".docx"）。拡張子がなければ空文字列
std::wstring GetExtension(const std::wstring& path);

/// ディレクトリとファイル名を連結する
std::wstring JoinPath(const std::wstring& dir, const std::wstring& name);

/// 絶対パス（ドライブ指定または UNC）かどうか
bool IsAbsolutePath(const std::wstring& path);

bool FileExists(const std::wstring& path);
bool DirectoryExists(const std::wstring& path);

/// ディレクトリを（親ディレクトリも含めて）作成する
bool EnsureDirectory(const std::wstring& path);

/// ディレクトリを中身ごと削除する（読み取り専用属性も解除する）
void DeleteDirectoryTree(const std::wstring& path);

/// ユーザーのテンポラリディレクトリ（末尾の '\' なし）
std::wstring GetTempDirectory();

/// 環境変数を展開する
std::wstring ExpandEnvironment(const std::wstring& s);

/// レジストリの文字列値を読む。64bit ビュー → 32bit ビューの順に探す。見つからなければ空文字列
std::wstring ReadRegistryString(HKEY root, const wchar_t* subKey, const wchar_t* valueName);

/// GetLastError() の値をメッセージ文字列にする
std::wstring FormatErrorMessage(DWORD error);

/// コマンドライン引数として安全になるようにダブルクォートで囲む
std::wstring QuoteArg(const std::wstring& arg);

std::wstring ToLower(std::wstring s);
std::wstring Trim(const std::wstring& s);

/// 大文字小文字を区別せずに部分文字列を含むか
bool ContainsNoCase(const std::wstring& haystack, const std::wstring& needle);

/// エラーメッセージを表示する
void ShowError(const std::wstring& message);

/// 情報メッセージを表示する
void ShowInfo(const std::wstring& message);

} // namespace xdd
