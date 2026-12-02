// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// Config.cpp : 設定ファイル (xdocdiff-git.ini) の読み込み
//
// GetPrivateProfileString は値の前後のダブルクォートを勝手に取り除いてしまい、
// コマンドラインを書く設定項目と相性が悪いため、簡易パーサを自前で持つ。

#include "Config.h"
#include "Util.h"

#include <vector>

namespace xdd {

namespace {

/// ファイル全体を読み、UTF-8（BOM 有無とも）または ANSI(Shift_JIS) として解釈する
bool ReadTextFile(const std::wstring& path, std::wstring& text)
{
	HANDLE h = CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr,
		OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr);
	if (h == INVALID_HANDLE_VALUE) return false;

	LARGE_INTEGER size{};
	if (!GetFileSizeEx(h, &size) || size.QuadPart > 1024 * 1024) {
		CloseHandle(h);
		return false;
	}

	std::vector<char> bytes(static_cast<size_t>(size.QuadPart));
	DWORD read = 0;
	BOOL ok = bytes.empty() ? TRUE : ReadFile(h, bytes.data(), static_cast<DWORD>(bytes.size()), &read, nullptr);
	CloseHandle(h);
	if (!ok) return false;
	bytes.resize(read);

	const char* p = bytes.data();
	int len = static_cast<int>(bytes.size());
	if (len >= 3 && static_cast<unsigned char>(p[0]) == 0xEF && static_cast<unsigned char>(p[1]) == 0xBB &&
		static_cast<unsigned char>(p[2]) == 0xBF) {
		p += 3;
		len -= 3;
	}
	if (len == 0) {
		text.clear();
		return true;
	}

	// まず厳密な UTF-8 として、失敗したら ANSI コードページとして変換する
	UINT codePage = CP_UTF8;
	DWORD flags = MB_ERR_INVALID_CHARS;
	int n = MultiByteToWideChar(codePage, flags, p, len, nullptr, 0);
	if (n == 0) {
		codePage = CP_ACP;
		flags = 0;
		n = MultiByteToWideChar(codePage, flags, p, len, nullptr, 0);
		if (n == 0) return false;
	}
	text.assign(n, L'\0');
	MultiByteToWideChar(codePage, flags, p, len, text.data(), n);
	return true;
}

bool ParseBool(const std::wstring& v)
{
	std::wstring s = ToLower(v);
	return s == L"1" || s == L"true" || s == L"yes" || s == L"on";
}

} // namespace

Config LoadConfig(const std::wstring& iniPath)
{
	Config config;

	std::wstring text;
	if (!ReadTextFile(iniPath, text)) return config;

	bool inSection = false;
	size_t pos = 0;
	while (pos <= text.size()) {
		size_t eol = text.find(L'\n', pos);
		if (eol == std::wstring::npos) eol = text.size();
		std::wstring line = Trim(text.substr(pos, eol - pos));
		pos = eol + 1;

		if (line.empty() || line[0] == L';' || line[0] == L'#') continue;

		if (line[0] == L'[') {
			size_t close = line.find(L']');
			std::wstring section = close == std::wstring::npos ? line.substr(1) : line.substr(1, close - 1);
			inSection = ToLower(Trim(section)) == L"xdocdiff-git";
			continue;
		}
		if (!inSection) continue;

		size_t eq = line.find(L'=');
		if (eq == std::wstring::npos) continue;
		std::wstring key = ToLower(Trim(line.substr(0, eq)));
		std::wstring value = Trim(line.substr(eq + 1));

		if (key == L"difftool") {
			config.diffTool = value;
		}
		else if (key == L"xdoc2txt") {
			config.xdoc2txtPath = ExpandEnvironment(value);
		}
		else if (key == L"xdoc2txtoptions") {
			config.xdoc2txtOptions = value;
		}
		else if (key == L"converttimeout") {
			unsigned long sec = wcstoul(value.c_str(), nullptr, 10);
			if (sec > 0) config.convertTimeoutSec = static_cast<unsigned>(sec);
		}
		else if (key == L"keeptemp") {
			config.keepTemp = ParseBool(value);
		}
		else if (key == L"debug") {
			config.debug = ParseBool(value);
		}
	}
	return config;
}

} // namespace xdd
