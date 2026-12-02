// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// DiffTool.cpp : 差分ツールの決定と起動

#include "DiffTool.h"
#include "Util.h"

#include <vector>

namespace xdd {

namespace {

/// TortoiseGit 内蔵の差分ツール (TortoiseGitMerge.exe) のパスを返す
std::wstring GetTortoiseGitMergePath()
{
	std::wstring path = ReadRegistryString(HKEY_LOCAL_MACHINE, L"SOFTWARE\\TortoiseGit", L"TMergePath");
	if (!path.empty() && FileExists(path)) return path;

	std::wstring dir = ReadRegistryString(HKEY_LOCAL_MACHINE, L"SOFTWARE\\TortoiseGit", L"Directory");
	if (!dir.empty()) {
		path = JoinPath(JoinPath(dir, L"bin"), L"TortoiseGitMerge.exe");
		if (FileExists(path)) return path;
	}

	path = ExpandEnvironment(L"%ProgramFiles%\\TortoiseGit\\bin\\TortoiseGitMerge.exe");
	if (FileExists(path)) return path;

	return L"";
}

} // namespace

bool ResolveDiffCommand(const Config& config, const std::wstring& selfExeName, std::wstring& command,
	std::wstring& error)
{
	// 1. 設定ファイルで明示された差分ツール
	if (!config.diffTool.empty()) {
		command = config.diffTool;
		return true;
	}

	// 2. TortoiseGit の「設定 → 差分ビューア → 外部」で指定された差分ツール
	//    先頭が '#' の場合は「TortoiseGitMerge (内蔵)」が選ばれている。
	//    xdocdiff-git 自身が指定されている場合も無限に起動しないよう無視する。
	std::wstring diff = Trim(ReadRegistryString(HKEY_CURRENT_USER, L"Software\\TortoiseGit", L"Diff"));
	if (!diff.empty() && diff[0] != L'#' && !ContainsNoCase(diff, selfExeName)) {
		command = diff;
		return true;
	}

	// 3. TortoiseGitMerge
	std::wstring merge = GetTortoiseGitMergePath();
	if (merge.empty()) {
		error = L"差分ツールが見つかりません。\n"
			L"TortoiseGit がインストールされているか確認するか、"
			L"xdocdiff-git.ini の DiffTool で差分ツールを指定してください。";
		return false;
	}
	command = QuoteArg(merge) + L" /base:%base /mine:%mine /basename:%bname /minename:%yname";
	return true;
}

std::wstring ExpandDiffCommand(const std::wstring& command, const DiffParams& params)
{
	std::wstring tmpl = command;
	if (tmpl.find(L"%base") == std::wstring::npos && tmpl.find(L"%mine") == std::wstring::npos) {
		tmpl += L" %base %mine";
	}

	struct Token {
		const wchar_t* name;
		const std::wstring* value;
	};
	const Token tokens[] = {
		{ L"%base", &params.base },
		{ L"%mine", &params.mine },
		{ L"%bname", &params.bname },
		{ L"%yname", &params.yname },
		{ L"%fname", &params.yname },
	};

	// 置換後の文字列を再走査しないよう、1 パスで置換する
	std::wstring result;
	size_t i = 0;
	while (i < tmpl.size()) {
		bool replaced = false;
		if (tmpl[i] == L'%') {
			for (const Token& t : tokens) {
				size_t len = wcslen(t.name);
				if (tmpl.compare(i, len, t.name) != 0) continue;

				// 設定側で既に "%base" のように引用符で囲まれていれば、そのまま埋め込む
				bool alreadyQuoted = i > 0 && tmpl[i - 1] == L'"' && i + len < tmpl.size() && tmpl[i + len] == L'"';
				result += alreadyQuoted ? *t.value : QuoteArg(*t.value);
				i += len;
				replaced = true;
				break;
			}
		}
		if (!replaced) {
			result += tmpl[i];
			++i;
		}
	}
	return result;
}

bool RunAndWait(const std::wstring& commandLine, unsigned long long& elapsedMs, std::wstring& error)
{
	std::vector<wchar_t> cmdBuf(commandLine.begin(), commandLine.end());
	cmdBuf.push_back(L'\0');

	STARTUPINFOW si{};
	si.cb = sizeof(si);
	PROCESS_INFORMATION pi{};

	// アプリケーション名は指定しない。TortoiseGit の設定値は
	// 「C:\Program Files\WinMerge\WinMergeU.exe -e ...」のように exe パスが引用符で囲まれて
	// いないことがあるが、CreateProcess がスペース区切りで順に探して解決してくれる。
	ULONGLONG start = GetTickCount64();
	if (!CreateProcessW(nullptr, cmdBuf.data(), nullptr, nullptr, FALSE, 0, nullptr, nullptr, &si, &pi)) {
		error = L"差分ツールを起動できません。\n" + commandLine + L"\n\n" + FormatErrorMessage(GetLastError());
		return false;
	}

	WaitForSingleObject(pi.hProcess, INFINITE);
	elapsedMs = GetTickCount64() - start;

	CloseHandle(pi.hThread);
	CloseHandle(pi.hProcess);
	return true;
}

} // namespace xdd
