// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// Util.cpp : パス操作・レジストリ・メッセージ表示などの共通ユーティリティ

#include "Util.h"

#include <shlobj.h>
#include <iterator>
#include <vector>

namespace xdd {

std::wstring GetModulePath()
{
	std::wstring buf(MAX_PATH, L'\0');
	for (;;) {
		DWORD n = GetModuleFileNameW(nullptr, buf.data(), static_cast<DWORD>(buf.size()));
		if (n == 0) return L"";
		if (n < buf.size()) {
			buf.resize(n);
			return buf;
		}
		buf.resize(buf.size() * 2);
	}
}

std::wstring GetDirectoryName(const std::wstring& path)
{
	size_t pos = path.find_last_of(L"\\/");
	return pos == std::wstring::npos ? std::wstring() : path.substr(0, pos);
}

std::wstring GetFileName(const std::wstring& path)
{
	size_t pos = path.find_last_of(L"\\/");
	return pos == std::wstring::npos ? path : path.substr(pos + 1);
}

std::wstring GetExtension(const std::wstring& path)
{
	std::wstring name = GetFileName(path);
	size_t pos = name.find_last_of(L'.');
	if (pos == std::wstring::npos || pos == 0) return L"";
	return ToLower(name.substr(pos));
}

std::wstring JoinPath(const std::wstring& dir, const std::wstring& name)
{
	if (dir.empty()) return name;
	wchar_t last = dir.back();
	if (last == L'\\' || last == L'/') return dir + name;
	return dir + L"\\" + name;
}

bool IsAbsolutePath(const std::wstring& path)
{
	if (path.size() >= 2 && path[1] == L':') return true;
	if (path.size() >= 2 && path[0] == L'\\' && path[1] == L'\\') return true;
	return false;
}

bool FileExists(const std::wstring& path)
{
	DWORD attr = GetFileAttributesW(path.c_str());
	return attr != INVALID_FILE_ATTRIBUTES && !(attr & FILE_ATTRIBUTE_DIRECTORY);
}

bool DirectoryExists(const std::wstring& path)
{
	DWORD attr = GetFileAttributesW(path.c_str());
	return attr != INVALID_FILE_ATTRIBUTES && (attr & FILE_ATTRIBUTE_DIRECTORY);
}

bool EnsureDirectory(const std::wstring& path)
{
	if (DirectoryExists(path)) return true;
	SHCreateDirectoryExW(nullptr, path.c_str(), nullptr);
	return DirectoryExists(path);
}

void DeleteDirectoryTree(const std::wstring& dir)
{
	WIN32_FIND_DATAW fd;
	HANDLE h = FindFirstFileW(JoinPath(dir, L"*").c_str(), &fd);
	if (h != INVALID_HANDLE_VALUE) {
		do {
			std::wstring name = fd.cFileName;
			if (name == L"." || name == L"..") continue;

			std::wstring full = JoinPath(dir, name);
			if (fd.dwFileAttributes & FILE_ATTRIBUTE_READONLY) {
				SetFileAttributesW(full.c_str(), fd.dwFileAttributes & ~FILE_ATTRIBUTE_READONLY);
			}

			if (fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) {
				if (fd.dwFileAttributes & FILE_ATTRIBUTE_REPARSE_POINT) {
					RemoveDirectoryW(full.c_str());		// ジャンクション等はリンク先を辿らない
				}
				else {
					DeleteDirectoryTree(full);
				}
			}
			else {
				DeleteFileW(full.c_str());
			}
		} while (FindNextFileW(h, &fd));
		FindClose(h);
	}
	RemoveDirectoryW(dir.c_str());
}

std::wstring GetTempDirectory()
{
	wchar_t buf[MAX_PATH + 2] = {};
	DWORD n = GetTempPathW(static_cast<DWORD>(std::size(buf)), buf);
	std::wstring dir(buf, n);
	while (!dir.empty() && (dir.back() == L'\\' || dir.back() == L'/')) dir.pop_back();
	return dir;
}

std::wstring ExpandEnvironment(const std::wstring& s)
{
	DWORD n = ExpandEnvironmentStringsW(s.c_str(), nullptr, 0);
	if (n == 0) return s;
	std::wstring buf(n, L'\0');
	n = ExpandEnvironmentStringsW(s.c_str(), buf.data(), n);
	if (n == 0) return s;
	buf.resize(n - 1);	// 終端の NUL を除く
	return buf;
}

std::wstring ReadRegistryString(HKEY root, const wchar_t* subKey, const wchar_t* valueName)
{
	// TortoiseGit は 64bit 版が一般的なので、まず 64bit ビューを見る
	const DWORD views[] = { RRF_SUBKEY_WOW6464KEY, RRF_SUBKEY_WOW6432KEY };

	for (DWORD view : views) {
		// RRF_RT_REG_SZ を指定すると REG_EXPAND_SZ も展開されて返る
		const DWORD flags = RRF_RT_REG_SZ | view;
		DWORD size = 0;
		LSTATUS st = RegGetValueW(root, subKey, valueName, flags, nullptr, nullptr, &size);
		if (st != ERROR_SUCCESS) continue;

		std::vector<wchar_t> buf;
		do {
			buf.assign(size / sizeof(wchar_t) + 2, L'\0');
			size = static_cast<DWORD>(buf.size() * sizeof(wchar_t));
			st = RegGetValueW(root, subKey, valueName, flags, nullptr, buf.data(), &size);
		} while (st == ERROR_MORE_DATA);

		if (st == ERROR_SUCCESS) return std::wstring(buf.data());
	}
	return L"";
}

std::wstring FormatErrorMessage(DWORD error)
{
	LPWSTR msg = nullptr;
	DWORD n = FormatMessageW(
		FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS,
		nullptr, error, 0, reinterpret_cast<LPWSTR>(&msg), 0, nullptr);

	std::wstring result;
	if (n != 0 && msg != nullptr) {
		result.assign(msg, n);
		LocalFree(msg);
		result = Trim(result);
	}
	result += L" (code=" + std::to_wstring(error) + L")";
	return result;
}

std::wstring QuoteArg(const std::wstring& arg)
{
	// CommandLineToArgvW / MSVC CRT のパース規則に合わせてエスケープする
	std::wstring r = L"\"";
	for (auto it = arg.begin(); ; ++it) {
		size_t backslashes = 0;
		while (it != arg.end() && *it == L'\\') {
			++it;
			++backslashes;
		}

		if (it == arg.end()) {
			r.append(backslashes * 2, L'\\');
			break;
		}
		if (*it == L'"') {
			r.append(backslashes * 2 + 1, L'\\');
			r.push_back(L'"');
		}
		else {
			r.append(backslashes, L'\\');
			r.push_back(*it);
		}
	}
	r.push_back(L'"');
	return r;
}

std::wstring ToLower(std::wstring s)
{
	if (!s.empty()) CharLowerBuffW(s.data(), static_cast<DWORD>(s.size()));
	return s;
}

std::wstring Trim(const std::wstring& s)
{
	const wchar_t* ws = L" \t\r\n\v\f";
	size_t b = s.find_first_not_of(ws);
	if (b == std::wstring::npos) return L"";
	size_t e = s.find_last_not_of(ws);
	return s.substr(b, e - b + 1);
}

bool ContainsNoCase(const std::wstring& haystack, const std::wstring& needle)
{
	if (needle.empty()) return false;
	return ToLower(haystack).find(ToLower(needle)) != std::wstring::npos;
}

void ShowError(const std::wstring& message)
{
	MessageBoxW(nullptr, message.c_str(), kAppName, MB_OK | MB_ICONERROR | MB_SETFOREGROUND);
}

void ShowInfo(const std::wstring& message)
{
	MessageBoxW(nullptr, message.c_str(), kAppName, MB_OK | MB_ICONINFORMATION | MB_SETFOREGROUND);
}

} // namespace xdd
