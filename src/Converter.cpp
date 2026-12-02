// xdocdiff-git - TortoiseGit で Word / Excel / PowerPoint / PDF などの差分を見るためのツール
//
// Converter.cpp : xdoc2txt.exe を使って文書ファイルをテキストに変換する
//
// xdoc2txt.exe は ANSI(Shift_JIS) のプログラムなので、Unicode のファイル名や
// 長いパスを直接渡すと失敗することがある。そこで、
//   1. 変換元を作業ディレクトリに ASCII 名 ("source.<拡張子>") でコピーし、
//   2. 作業ディレクトリをカレントにして相対パスで xdoc2txt.exe に渡し、
//   3. 標準出力を一時ファイル (raw.txt, Shift_JIS) へリダイレクトし、
//   4. それを UTF-8 (BOM 付き) に変換して出力ファイルを作る
// という手順で変換する。xdoc2txt は拡張子で文書の種類を判別するため、拡張子は維持する。
//
// 4. の際、xdoc2txt が出力する数値文字参照 (&#12503; など) を元の文字に戻す。
// openpyxl など Excel 以外で作られた .xlsx は文字列を inline string 形式で持っており、
// xdoc2txt (1.35) はその日本語を数値文字参照のまま出力してしまうため。

#include "Converter.h"
#include "Util.h"

#include <memory>
#include <vector>

namespace xdd {

namespace {

constexpr const wchar_t* kXdoc2txtExe = L"xdoc2txt.exe";

/// xdoc2txt.exe の出力の文字コード（UTF-8 でも UTF-16 でもない場合。-s: Shift_JIS が既定）
constexpr UINT kXdoc2txtCodePage = 932;

/// ハンドルを自動で閉じる小さなヘルパ
struct HandleGuard {
	HANDLE h = INVALID_HANDLE_VALUE;
	explicit HandleGuard(HANDLE handle) : h(handle) {}
	~HandleGuard() { close(); }
	HandleGuard(const HandleGuard&) = delete;
	HandleGuard& operator=(const HandleGuard&) = delete;
	bool valid() const { return h != INVALID_HANDLE_VALUE && h != nullptr; }
	void close()
	{
		if (valid()) CloseHandle(h);
		h = INVALID_HANDLE_VALUE;
	}
};

/// ファイルが存在しない、または空かどうか
bool IsMissingOrEmpty(const std::wstring& path)
{
	WIN32_FILE_ATTRIBUTE_DATA data{};
	if (!GetFileAttributesExW(path.c_str(), GetFileExInfoStandard, &data)) return true;
	if (data.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY) return true;
	return data.nFileSizeHigh == 0 && data.nFileSizeLow == 0;
}

/// 出力ファイル名を作る。
/// "a.xlsx" → "a_xlsx.txt"。"a.xlsx.txt" のような名前にすると、WinMerge の
/// CompareMSExcelFiles プラグイン等（\.xlsx(\..*)?$ に一致）が抽出済みテキストに
/// 再度適用されてしまうため、元の拡張子の '.' は '_' に置き換える。
std::wstring MakeTextFileName(const std::wstring& srcPath)
{
	std::wstring name = GetFileName(srcPath);
	if (name.empty()) name = L"file";
	size_t dot = name.find_last_of(L'.');
	if (dot != std::wstring::npos && dot > 0) name[dot] = L'_';
	return name + L".txt";
}

bool IsAsciiDigit(wchar_t c, bool hex)
{
	if (c >= L'0' && c <= L'9') return true;
	return hex && ((c >= L'a' && c <= L'f') || (c >= L'A' && c <= L'F'));
}

unsigned DigitValue(wchar_t c)
{
	if (c >= L'0' && c <= L'9') return c - L'0';
	if (c >= L'a' && c <= L'f') return c - L'a' + 10;
	return c - L'A' + 10;
}

/// 数値文字参照 (&#NNNN; / &#xHHHH;) を文字に戻す
std::wstring DecodeNumericCharRefs(const std::wstring& s)
{
	std::wstring r;
	r.reserve(s.size());

	size_t i = 0;
	while (i < s.size()) {
		if (s[i] == L'&' && i + 2 < s.size() && s[i + 1] == L'#') {
			size_t j = i + 2;
			bool hex = false;
			if (s[j] == L'x' || s[j] == L'X') {
				hex = true;
				++j;
			}
			const size_t start = j;
			unsigned long cp = 0;
			while (j < s.size() && j - start < 7 && IsAsciiDigit(s[j], hex)) {
				cp = cp * (hex ? 16 : 10) + DigitValue(s[j]);
				++j;
			}
			bool valid = j > start && j < s.size() && s[j] == L';' && cp != 0 && cp <= 0x10FFFF &&
				!(cp >= 0xD800 && cp <= 0xDFFF);
			if (valid) {
				if (cp >= 0x10000) {
					cp -= 0x10000;
					r.push_back(static_cast<wchar_t>(0xD800 + (cp >> 10)));
					r.push_back(static_cast<wchar_t>(0xDC00 + (cp & 0x3FF)));
				}
				else {
					r.push_back(static_cast<wchar_t>(cp));
				}
				i = j + 1;
				continue;
			}
		}
		r.push_back(s[i]);
		++i;
	}
	return r;
}

/// ファイル全体を読む
bool ReadAllBytes(const std::wstring& path, std::vector<char>& bytes)
{
	HandleGuard h(CreateFileW(path.c_str(), GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, nullptr,
		OPEN_EXISTING, FILE_ATTRIBUTE_NORMAL, nullptr));
	if (!h.valid()) return false;

	LARGE_INTEGER size{};
	if (!GetFileSizeEx(h.h, &size) || size.QuadPart > 0x7FFFFFFF) return false;

	bytes.resize(static_cast<size_t>(size.QuadPart));
	size_t done = 0;
	while (done < bytes.size()) {
		DWORD read = 0;
		if (!ReadFile(h.h, bytes.data() + done, static_cast<DWORD>(bytes.size() - done), &read, nullptr)) return false;
		if (read == 0) break;
		done += read;
	}
	bytes.resize(done);
	return true;
}

/// xdoc2txt の出力を文字列にする。
/// 1.35 は Shift_JIS 固定だが、新しい版を UTF-8 / UTF-16 出力オプション付きで使う場合にも
/// 対応できるよう、BOM と UTF-8 としての妥当性で文字コードを判定する。
std::wstring DecodeXdoc2txtOutput(const std::vector<char>& bytes)
{
	const char* p = bytes.data();
	size_t len = bytes.size();
	auto u = [&](size_t i) { return static_cast<unsigned char>(p[i]); };

	if (len >= 2 && u(0) == 0xFF && u(1) == 0xFE) {
		return std::wstring(reinterpret_cast<const wchar_t*>(p + 2), (len - 2) / sizeof(wchar_t));
	}

	UINT codePage = kXdoc2txtCodePage;
	if (len >= 3 && u(0) == 0xEF && u(1) == 0xBB && u(2) == 0xBF) {
		codePage = CP_UTF8;
		p += 3;
		len -= 3;
	}
	else if (len > 0 && MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, p, static_cast<int>(len), nullptr, 0) > 0) {
		codePage = CP_UTF8;		// 日本語の Shift_JIS が偶然 UTF-8 として妥当になることはまずない
	}
	if (len == 0) return L"";

	int n = MultiByteToWideChar(codePage, 0, p, static_cast<int>(len), nullptr, 0);
	std::wstring text(n, L'\0');
	MultiByteToWideChar(codePage, 0, p, static_cast<int>(len), text.data(), n);
	return text;
}

/// xdoc2txt の出力を、数値文字参照を戻して UTF-8 (BOM 付き) で書き出す
bool WriteAsUtf8(const std::vector<char>& raw, const std::wstring& path)
{
	std::wstring text = DecodeNumericCharRefs(DecodeXdoc2txtOutput(raw));

	std::string utf8 = "\xEF\xBB\xBF";
	if (!text.empty()) {
		int n = WideCharToMultiByte(CP_UTF8, 0, text.data(), static_cast<int>(text.size()), nullptr, 0, nullptr, nullptr);
		size_t bom = utf8.size();
		utf8.resize(bom + n);
		WideCharToMultiByte(CP_UTF8, 0, text.data(), static_cast<int>(text.size()), utf8.data() + bom, n, nullptr,
			nullptr);
	}

	HandleGuard h(CreateFileW(path.c_str(), GENERIC_WRITE, FILE_SHARE_READ, nullptr, CREATE_ALWAYS,
		FILE_ATTRIBUTE_NORMAL, nullptr));
	if (!h.valid()) return false;
	size_t done = 0;
	while (done < utf8.size()) {
		DWORD written = 0;
		if (!WriteFile(h.h, utf8.data() + done, static_cast<DWORD>(utf8.size() - done), &written, nullptr)) return false;
		done += written;
	}
	return true;
}

/// xdoc2txt.exe を実行する。標準出力・標準エラーは outFile へ書き込む。
/// 比較元と比較先を並列に変換するので、子プロセスには自分の出力ハンドルだけを継承させる。
bool RunXdoc2txt(const std::wstring& xdoc2txt, const std::wstring& options, const std::wstring& inputName,
	const std::wstring& workDir, const std::wstring& outFile, unsigned long timeoutMs, std::wstring& error)
{
	SECURITY_ATTRIBUTES sa{ sizeof(sa), nullptr, TRUE };
	HandleGuard out(CreateFileW(outFile.c_str(), GENERIC_WRITE, FILE_SHARE_READ, &sa, CREATE_ALWAYS,
		FILE_ATTRIBUTE_NORMAL, nullptr));
	if (!out.valid()) {
		error = L"出力ファイルを作成できません。\n" + outFile + L"\n" + FormatErrorMessage(GetLastError());
		return false;
	}
	HandleGuard nul(CreateFileW(L"NUL", GENERIC_READ, FILE_SHARE_READ | FILE_SHARE_WRITE, &sa, OPEN_EXISTING,
		FILE_ATTRIBUTE_NORMAL, nullptr));

	HANDLE inherit[2] = { out.h, nul.valid() ? nul.h : out.h };
	const DWORD inheritCount = nul.valid() ? 2 : 1;

	SIZE_T attrSize = 0;
	InitializeProcThreadAttributeList(nullptr, 1, 0, &attrSize);
	std::unique_ptr<char[]> attrBuf(new char[attrSize]);
	auto attrList = reinterpret_cast<LPPROC_THREAD_ATTRIBUTE_LIST>(attrBuf.get());
	if (!InitializeProcThreadAttributeList(attrList, 1, 0, &attrSize)) {
		error = L"プロセス属性を初期化できません。\n" + FormatErrorMessage(GetLastError());
		return false;
	}
	UpdateProcThreadAttribute(attrList, 0, PROC_THREAD_ATTRIBUTE_HANDLE_LIST, inherit, inheritCount * sizeof(HANDLE),
		nullptr, nullptr);

	std::wstring cmd = QuoteArg(xdoc2txt);
	if (!options.empty()) cmd += L" " + options;
	cmd += L" " + inputName;
	std::vector<wchar_t> cmdBuf(cmd.begin(), cmd.end());
	cmdBuf.push_back(L'\0');

	STARTUPINFOEXW si{};
	si.StartupInfo.cb = sizeof(si);
	si.StartupInfo.dwFlags = STARTF_USESTDHANDLES | STARTF_USESHOWWINDOW;
	si.StartupInfo.wShowWindow = SW_HIDE;
	si.StartupInfo.hStdInput = nul.valid() ? nul.h : nullptr;
	si.StartupInfo.hStdOutput = out.h;
	si.StartupInfo.hStdError = out.h;	// エラーメッセージも差分画面に出るようにする
	si.lpAttributeList = attrList;

	PROCESS_INFORMATION pi{};
	BOOL created = CreateProcessW(xdoc2txt.c_str(), cmdBuf.data(), nullptr, nullptr, TRUE,
		CREATE_NO_WINDOW | EXTENDED_STARTUPINFO_PRESENT, nullptr, workDir.c_str(), &si.StartupInfo, &pi);
	DWORD createError = GetLastError();
	DeleteProcThreadAttributeList(attrList);
	if (!created) {
		error = L"xdoc2txt.exe を起動できません。\n" + xdoc2txt + L"\n" + FormatErrorMessage(createError);
		return false;
	}
	HandleGuard process(pi.hProcess);
	HandleGuard thread(pi.hThread);

	if (WaitForSingleObject(pi.hProcess, timeoutMs) != WAIT_OBJECT_0) {
		TerminateProcess(pi.hProcess, 1);
		WaitForSingleObject(pi.hProcess, 5000);
		error = L"テキスト変換がタイムアウトしました（" + std::to_wstring(timeoutMs / 1000) +
			L" 秒）。\nxdocdiff-git.ini の ConvertTimeout で時間を延ばせます。";
		return false;
	}
	return true;
}

/// exe のバージョンリソースからメジャーバージョンを取得する。取得できなければ 0
/// （xdoc2txt 1.x にはバージョンリソースがない）
unsigned GetFileMajorVersion(const std::wstring& path)
{
	DWORD handle = 0;
	DWORD size = GetFileVersionInfoSizeW(path.c_str(), &handle);
	if (size == 0) return 0;

	std::vector<BYTE> buf(size);
	if (!GetFileVersionInfoW(path.c_str(), 0, size, buf.data())) return 0;

	VS_FIXEDFILEINFO* info = nullptr;
	UINT len = 0;
	if (!VerQueryValueW(buf.data(), L"\\", reinterpret_cast<void**>(&info), &len) || info == nullptr) return 0;
	return HIWORD(info->dwFileVersionMS);
}

/// オプション文字列に、出力の文字コード指定が含まれているか
bool HasEncodingOption(const std::wstring& options)
{
	size_t pos = 0;
	while (pos < options.size()) {
		size_t start = options.find_first_not_of(L" \t", pos);
		if (start == std::wstring::npos) break;
		size_t end = options.find_first_of(L" \t", start);
		if (end == std::wstring::npos) end = options.size();
		std::wstring token = ToLower(options.substr(start, end - start));
		if (token == L"-s" || token == L"-j" || token == L"-e" || token == L"-u" || token == L"-8") return true;
		pos = end;
	}
	return false;
}

} // namespace

std::wstring MakeXdoc2txtOptions(const std::wstring& xdoc2txt, const std::wstring& userOptions)
{
	if (HasEncodingOption(userOptions) || GetFileMajorVersion(xdoc2txt) < 2) return userOptions;
	return userOptions.empty() ? L"-8" : L"-8 " + userOptions;
}

std::wstring FindXdoc2txt(const Config& config, const std::wstring& exeDir)
{
	// 1. 設定ファイルで明示されたパス
	if (!config.xdoc2txtPath.empty()) {
		std::wstring p = config.xdoc2txtPath;
		if (!IsAbsolutePath(p)) p = JoinPath(exeDir, p);
		if (FileExists(p)) return p;
	}

	// 2. exe と同じフォルダ（xdocdiff-svn と同じ配置）
	std::wstring local = JoinPath(exeDir, kXdoc2txtExe);
	if (FileExists(local)) return local;

	// 3. PATH
	wchar_t found[MAX_PATH] = {};
	if (SearchPathW(nullptr, kXdoc2txtExe, nullptr, MAX_PATH, found, nullptr) > 0) return found;

	// 4. 標準のインストール先、既存の xdocdiff (TortoiseSVN 版) のインストール先
	const wchar_t* candidates[] = {
		L"%ProgramFiles%\\xdocdiff-git\\xdoc2txt.exe",
		L"%ProgramFiles(x86)%\\xdocdiff\\xdoc2txt.exe",
		L"%ProgramFiles%\\xdocdiff\\xdoc2txt.exe",
	};
	for (const wchar_t* c : candidates) {
		std::wstring p = ExpandEnvironment(c);
		if (FileExists(p)) return p;
	}
	return L"";
}

bool ConvertToText(const std::wstring& xdoc2txt, const std::wstring& options, const std::wstring& srcPath,
	const std::wstring& workDir, unsigned long timeoutMs, std::wstring& textPath, std::wstring& error)
{
	if (!EnsureDirectory(workDir)) {
		error = L"作業フォルダを作成できません。\n" + workDir + L"\n" + FormatErrorMessage(GetLastError());
		return false;
	}

	textPath = JoinPath(workDir, MakeTextFileName(srcPath));

	// 追加・削除されたファイルの比較では、片側が存在しない／空のことがある。
	// その場合は空のテキストとして扱う。
	if (IsMissingOrEmpty(srcPath)) {
		if (!WriteAsUtf8({}, textPath)) {
			error = L"出力ファイルを作成できません。\n" + textPath + L"\n" + FormatErrorMessage(GetLastError());
			return false;
		}
		return true;
	}

	// 変換元を ASCII 名でコピー（作業コピーのフォルダに .txt を作らないためでもある）
	const std::wstring inputName = L"source" + GetExtension(srcPath);
	const std::wstring inputPath = JoinPath(workDir, inputName);
	if (!CopyFileW(srcPath.c_str(), inputPath.c_str(), FALSE)) {
		error = L"ファイルをコピーできません。\n" + srcPath + L"\n" + FormatErrorMessage(GetLastError());
		return false;
	}
	SetFileAttributesW(inputPath.c_str(), FILE_ATTRIBUTE_NORMAL);	// 読み取り専用属性を解除しておく

	const std::wstring rawPath = JoinPath(workDir, L"raw.txt");
	bool ok = RunXdoc2txt(xdoc2txt, options, inputName, workDir, rawPath, timeoutMs, error);
	DeleteFileW(inputPath.c_str());

	if (ok) {
		std::vector<char> raw;
		if (!ReadAllBytes(rawPath, raw) || !WriteAsUtf8(raw, textPath)) {
			error = L"変換結果を書き出せません。\n" + textPath + L"\n" + FormatErrorMessage(GetLastError());
			ok = false;
		}
	}
	DeleteFileW(rawPath.c_str());
	return ok;
}

} // namespace xdd
