// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// XDocDiffGit.cpp : アプリケーションのエントリポイント
//
// 元になった xdocdiff (TortoiseSVN 版) : 2005 (C) S.Kohno
//
// 使い方（TortoiseGit の「設定 → 差分ビューア → 詳細」で拡張子ごとに登録する）:
//   "C:\Program Files (x86)\xdocdiff\xdocdiff-git.exe" %base %mine %bname %yname
//
// 処理の流れ:
//   1. %base / %mine のファイルを xdoc2txt.exe でテキストに変換する
//   2. TortoiseGit で設定されている差分ツール（なければ TortoiseGitMerge）で
//      変換後のテキスト同士を比較する
//   3. 差分ツールが終了したら一時ファイルを削除する

#include "Config.h"
#include "Converter.h"
#include "DiffTool.h"
#include "Util.h"

#include <shellapi.h>
#include <thread>
#include <vector>

using namespace xdd;

namespace {

/// 一時ファイルを置くフォルダ名（%TEMP% の下）
constexpr const wchar_t* kWorkRootName = L"xdocdiff-git";

/// この時間より古い作業フォルダは、次回起動時に削除する
constexpr ULONGLONG kStaleWorkDirAgeMs = 24ULL * 60 * 60 * 1000;

/// 差分ツールがこの時間より早く終了した場合は、一時ファイルを残しておく。
/// （シングルインスタンスで動く差分ツールは、既存のウィンドウにファイルを渡して
///   すぐに終了するため、その直後に削除すると比較できなくなる）
constexpr ULONGLONG kMinDiffToolLifetimeMs = 5000;

const wchar_t* const kUsage =
	L"xdocdiff-git - Word / Excel / PowerPoint / PDF などの文書をテキスト化して比較します。\n"
	L"\n"
	L"使い方:\n"
	L"  xdocdiff-git.exe <比較元> <比較先> [比較元の表示名] [比較先の表示名] [/debug]\n"
	L"\n"
	L"TortoiseGit の「設定 → 差分ビューア → 詳細...」で、拡張子ごとに次のように登録してください。\n"
	L"  \"<インストール先>\\xdocdiff-git.exe\" %base %mine %bname %yname";

/// 古い作業フォルダを削除する（前回、差分ツールがすぐ終了して残ったものなど）
void CleanupStaleWorkDirs(const std::wstring& root)
{
	FILETIME nowFt{};
	GetSystemTimeAsFileTime(&nowFt);
	ULARGE_INTEGER now{};
	now.LowPart = nowFt.dwLowDateTime;
	now.HighPart = nowFt.dwHighDateTime;

	WIN32_FIND_DATAW fd;
	HANDLE h = FindFirstFileW(JoinPath(root, L"*").c_str(), &fd);
	if (h == INVALID_HANDLE_VALUE) return;
	do {
		std::wstring name = fd.cFileName;
		if (name == L"." || name == L"..") continue;
		if (!(fd.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)) continue;

		ULARGE_INTEGER created{};
		created.LowPart = fd.ftCreationTime.dwLowDateTime;
		created.HighPart = fd.ftCreationTime.dwHighDateTime;
		ULONGLONG ageMs = now.QuadPart > created.QuadPart ? (now.QuadPart - created.QuadPart) / 10000 : 0;
		if (ageMs > kStaleWorkDirAgeMs) {
			DeleteDirectoryTree(JoinPath(root, name));
		}
	} while (FindNextFileW(h, &fd));
	FindClose(h);
}

/// 今回の実行用の作業フォルダのパスを作る（%TEMP%\xdocdiff-git\yyyyMMdd-HHmmss-pid）
std::wstring MakeWorkDirPath(const std::wstring& root)
{
	SYSTEMTIME st{};
	GetLocalTime(&st);
	wchar_t name[64];
	swprintf_s(name, L"%04u%02u%02u-%02u%02u%02u-%lu", st.wYear, st.wMonth, st.wDay, st.wHour, st.wMinute,
		st.wSecond, GetCurrentProcessId());
	return JoinPath(root, name);
}

/// 差分ツールに表示する名前を決める
std::wstring MakeDisplayName(const std::wstring& given, const std::wstring& path)
{
	std::wstring name = given.empty() ? GetFileName(path) : given;
	return name + L" (テキスト抽出)";
}

} // namespace

int APIENTRY wWinMain(_In_ HINSTANCE, _In_opt_ HINSTANCE, _In_ LPWSTR, _In_ int)
{
	// ---- 引数の解析 ----
	std::vector<std::wstring> args;
	bool debug = false;
	{
		int argc = 0;
		LPWSTR* argv = CommandLineToArgvW(GetCommandLineW(), &argc);
		if (argv == nullptr) return 1;
		for (int i = 1; i < argc; ++i) {
			std::wstring a = argv[i];
			std::wstring lower = ToLower(a);
			if (lower == L"/debug" || lower == L"--debug") {
				debug = true;
			}
			else if (lower == L"/?" || lower == L"-h" || lower == L"--help") {
				LocalFree(argv);
				ShowInfo(kUsage);
				return 0;
			}
			else {
				args.push_back(a);
			}
		}
		LocalFree(argv);
	}

	if (args.size() < 2) {
		ShowInfo(kUsage);
		return 1;
	}

	const std::wstring& basePath = args[0];
	const std::wstring& minePath = args[1];
	const std::wstring baseName = args.size() > 2 ? args[2] : L"";
	const std::wstring mineName = args.size() > 3 ? args[3] : L"";

	// ---- 設定の読み込み ----
	const std::wstring exePath = GetModulePath();
	const std::wstring exeDir = GetDirectoryName(exePath);
	const Config config = LoadConfig(JoinPath(exeDir, kConfigFileName));
	debug = debug || config.debug;

	const std::wstring xdoc2txt = FindXdoc2txt(config, exeDir);
	if (xdoc2txt.empty()) {
		ShowError(L"xdoc2txt.exe が見つかりません。\n"
			L"xdocdiff-git.exe と同じフォルダに xdoc2txt.exe を置いてください。\n"
			L"（xdoc2txt 1.x の場合は zlib.dll も必要です）\n\n"
			L"探したフォルダ: " + exeDir);
		return 1;
	}

	// ---- 作業フォルダの準備 ----
	const std::wstring workRoot = JoinPath(GetTempDirectory(), kWorkRootName);
	CleanupStaleWorkDirs(workRoot);

	const std::wstring workDir = MakeWorkDirPath(workRoot);
	if (!EnsureDirectory(workDir)) {
		ShowError(L"作業フォルダを作成できません。\n" + workDir + L"\n" + FormatErrorMessage(GetLastError()));
		return 1;
	}

	// ---- テキストに変換 ----
	// 大きなファイルでは 1 つに数十秒かかるので、比較元と比較先を並列に変換する。
	// 比較元と比較先が同じファイル名のこともあるので、別々のサブフォルダに出力する。
	const unsigned long timeoutMs = config.convertTimeoutSec * 1000UL;
	const std::wstring xdoc2txtOptions = MakeXdoc2txtOptions(xdoc2txt, config.xdoc2txtOptions);
	std::wstring baseText, mineText, baseError, mineError, error;
	bool baseOk = false;
	std::thread baseThread([&] {
		baseOk = ConvertToText(xdoc2txt, xdoc2txtOptions, basePath, JoinPath(workDir, L"base"), timeoutMs,
			baseText, baseError);
	});
	bool mineOk = ConvertToText(xdoc2txt, xdoc2txtOptions, minePath, JoinPath(workDir, L"mine"), timeoutMs,
		mineText, mineError);
	baseThread.join();

	if (!baseOk || !mineOk) {
		ShowError(!baseOk ? baseError : mineError);
		if (!config.keepTemp) DeleteDirectoryTree(workDir);
		return 1;
	}

	// ---- 差分ツールのコマンドラインを組み立てる ----
	std::wstring diffCommand;
	if (!ResolveDiffCommand(config, GetFileName(exePath), diffCommand, error)) {
		ShowError(error);
		if (!config.keepTemp) DeleteDirectoryTree(workDir);
		return 1;
	}

	DiffParams params;
	params.base = baseText;
	params.mine = mineText;
	params.bname = MakeDisplayName(baseName, basePath);
	params.yname = MakeDisplayName(mineName, minePath);
	const std::wstring commandLine = ExpandDiffCommand(diffCommand, params);

	if (debug) {
		std::wstring msg;
		msg += L"比較元: " + basePath + L"\n";
		msg += L"比較先: " + minePath + L"\n";
		msg += L"xdoc2txt: " + xdoc2txt + L" " + xdoc2txtOptions + L"\n";
		msg += L"作業フォルダ: " + workDir + L"\n\n";
		msg += L"差分ツール設定:\n" + diffCommand + L"\n\n";
		msg += L"実行するコマンド:\n" + commandLine + L"\n\n";
		msg += L"差分ツールを起動しますか？";
		if (MessageBoxW(nullptr, msg.c_str(), kAppName, MB_OKCANCEL | MB_ICONINFORMATION | MB_SETFOREGROUND) != IDOK) {
			if (!config.keepTemp) DeleteDirectoryTree(workDir);
			return 0;
		}
	}

	// ---- 差分ツールを起動し、終了を待つ ----
	unsigned long long elapsedMs = 0;
	if (!RunAndWait(commandLine, elapsedMs, error)) {
		ShowError(error);
		if (!config.keepTemp) DeleteDirectoryTree(workDir);
		return 1;
	}

	// 差分ツールがすぐに終了した場合は、まだファイルを読んでいる可能性があるので残しておく
	// （次回以降の起動時に、古いものから削除される）
	if (!config.keepTemp && elapsedMs >= kMinDiffToolLifetimeMs) {
		DeleteDirectoryTree(workDir);
	}
	return 0;
}
