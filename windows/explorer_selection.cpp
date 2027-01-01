#include "explorer_selection.h"

// This must be included before many other Windows headers.
#include <windows.h>

#include <algorithm>
#include <atlbase.h> // CComPtr（MinGW 下为自制 shim）
#include <shellapi.h> // DragQueryFileW
#include <shlobj.h>   // SID_STopLevelBrowser / SVGIO_SELECTION / IFolderView / 已知文件夹
#include <knownfolders.h>
#include <exdisp.h>   // IShellWindows / SWC_DESKTOP / SWFO_NEEDDISPATCH
#include <servprov.h> // IServiceProvider
#include <uiautomationclient.h> // UIA 通用选区读取（桌面兜底 / 第三方文件管理器）
#include <cwchar>
#include <string>
#include <vector>

#include "utils.h"

namespace clipshare_clipboard_listener {

	namespace {
		// ---------- 诊断日志 ----------
		// 每次调用重置，结束时整体追加到 %TEMP%\clipshare_selection.log。
		// 测试失败后把这个文件发回来即可精确定位失败的步骤。
		std::wstring g_diag;

		void Diag(const wchar_t* fmt, ...) {
			wchar_t buf[512];
			va_list ap;
			va_start(ap, fmt);
			_vsnwprintf(buf, 511, fmt, ap);
			va_end(ap);
			buf[511] = L'\0';
			g_diag += buf;
			g_diag += L"\r\n";
		}

		void DiagFlush(bool succeed, size_t pathCount) {
			wchar_t tmpDir[MAX_PATH] = { 0 };
			if (!GetTempPathW(MAX_PATH, tmpDir)) {
				g_diag.clear();
				return;
			}
			std::wstring logPath = std::wstring(tmpDir) + L"clipshare_selection.log";
			HANDLE h = CreateFileW(logPath.c_str(), GENERIC_READ, FILE_SHARE_READ, NULL,
				OPEN_EXISTING, 0, NULL);
			bool oversize = false;
			if (h != INVALID_HANDLE_VALUE) {
				LARGE_INTEGER sz;
				if (GetFileSizeEx(h, &sz) && sz.QuadPart > 262144) {
					oversize = true;
				}
				CloseHandle(h);
			}
			wchar_t head[64];
			SYSTEMTIME st;
			GetLocalTime(&st);
			_snwprintf(head, 63, L"[%04u-%02u-%02u %02u:%02u:%02u] ", st.wYear, st.wMonth,
				st.wDay, st.wHour, st.wMinute, st.wSecond);
			g_diag = std::wstring(head) + (succeed ? L"OK, " : L"FAIL, ") +
				std::to_wstring(pathCount) + L" files\r\n" + g_diag;
			// 日志超过 256KB 时重开（只保留最新），避免无限增长
			h = CreateFileW(logPath.c_str(), FILE_APPEND_DATA, FILE_SHARE_READ, NULL,
				oversize ? CREATE_ALWAYS : OPEN_ALWAYS, 0, NULL);
			if (h != INVALID_HANDLE_VALUE) {
				SetFilePointer(h, 0, NULL, FILE_END);
				DWORD written = 0;
				WriteFile(h, g_diag.data(), static_cast<DWORD>(g_diag.size() * sizeof(wchar_t)),
					&written, NULL);
				CloseHandle(h);
			}
			g_diag.clear();
		}

		// ---------- 通用小工具 ----------

		// 形如 X:\... 或 \\server\share\... 的字符串
		bool PathLike(const std::wstring& s) {
			if (s.size() < 3) {
				return false;
			}
			if (((s[0] >= L'a' && s[0] <= L'z') || (s[0] >= L'A' && s[0] <= L'Z')) &&
				s[1] == L':' && (s[2] == L'\\' || s[2] == L'/')) {
				return true;
			}
			if (s.size() >= 2 && s[0] == L'\\' && s[1] == L'\\') {
				return true;
			}
			return false;
		}

		bool FsExists(const std::wstring& p, bool wantDir) {
			DWORD attr = GetFileAttributesW(p.c_str());
			if (attr == INVALID_FILE_ATTRIBUTES) {
				return false;
			}
			bool isDir = (attr & FILE_ATTRIBUTE_DIRECTORY) != 0;
			return isDir == wantDir;
		}

		void DedupPreserveOrder(std::vector<std::wstring>& v) {
			std::vector<std::wstring> out;
			for (const auto& s : v) {
				if (std::find(out.begin(), out.end(), s) == out.end()) {
					out.push_back(s);
				}
			}
			v.swap(out);
		}

		// BSTR 自动释放
		struct BStrGuard {
			BSTR p = NULL;
			~BStrGuard() {
				if (p) {
					SysFreeString(p);
				}
			}
		};

		// 进入 COM STA；若线程已是其他 apartment（RPC_E_CHANGED_MODE）则直接沿用现有状态，
		// 仅在本次真正初始化成功时才配对 CoUninitialize。
		class ComScope {
		public:
			ComScope() {
				HRESULT hr = CoInitialize(NULL);
				initialized_ = SUCCEEDED(hr);
				usable_ = initialized_ || hr == RPC_E_CHANGED_MODE;
			}
			~ComScope() {
				if (initialized_) {
					CoUninitialize();
				}
			}
			bool usable() const { return usable_; }
		private:
			bool initialized_;
			bool usable_;
		};

		// UTF-8 → UTF-16
		bool Utf8ToWide(const std::string& in, std::wstring& out) {
			if (in.empty()) {
				return true;
			}
			int need = MultiByteToWideChar(CP_UTF8, 0, in.data(), static_cast<int>(in.size()),
				NULL, 0);
			if (need <= 0) {
				return false;
			}
			out.resize(need);
			MultiByteToWideChar(CP_UTF8, 0, in.data(), static_cast<int>(in.size()), &out[0], need);
			return true;
		}

		// ---------- 名字 → 完整路径解析 ----------

		// 在目录 dir 中解析显示名 name 对应的真实路径：
		// 1) dir\name 精确存在 → 直接用；
		// 2) 否则扫描目录，若恰好有一个文件"去掉最后一个扩展名后"等于 name
		//    （隐藏扩展名场景：Arke/资源管理器给屏幕阅读器的名字通常不含扩展名），
		//    唯一匹配才采用，避免 a.txt/a.pdf 歧义误选。
		bool TryJoinName(const std::wstring& dir, const std::wstring& name, std::wstring& out) {
			if (dir.empty() || name.empty() || name.size() > 260) {
				return false;
			}
			std::wstring sep = dir[dir.size() - 1] == L'\\' ? L"" : L"\\";
			std::wstring p = dir + sep + name;
			if (FsExists(p, false) || FsExists(p, true)) {
				out = p;
				return true;
			}
			std::vector<std::wstring> matches;
			WIN32_FIND_DATAW fd;
			HANDLE h = FindFirstFileW((dir + L"\\*").c_str(), &fd);
			if (h != INVALID_HANDLE_VALUE) {
				do {
					if (wcscmp(fd.cFileName, L".") == 0 || wcscmp(fd.cFileName, L"..") == 0) {
						continue;
					}
					std::wstring fn = fd.cFileName;
					size_t dot = fn.find_last_of(L'.');
					if (dot == std::wstring::npos || dot == 0) {
						continue;
					}
					std::wstring stem = fn.substr(0, dot);
					if (_wcsicmp(stem.c_str(), name.c_str()) == 0) {
						matches.push_back(fn);
					}
				} while (FindNextFileW(h, &fd));
				FindClose(h);
			}
			if (matches.size() == 1) {
				out = dir + sep + matches[0];
				return FsExists(out, false) || FsExists(out, true);
			}
			return false;
		}

		// 从一堆候选值中解析出选中文件路径：
		// 1) 值本身就是存在的完整文件路径 → 直接采用；
		// 2) 否则按"文件名 + 目录候选"拼接并验证真实存在（名字可能带
		//    "名字, 大小, 类型"之类的屏幕阅读器风格后缀，逐级在 ", " 处截短重试）。
		bool ResolveItemsFromValues(const std::vector<std::wstring>& values,
			std::vector<std::wstring>& paths, int& joinedCount) {
			std::vector<std::wstring> fullPaths;
			std::vector<std::wstring> dirs;
			for (const auto& v : values) {
				if (v.empty() || !PathLike(v)) {
					continue;
				}
				if (FsExists(v, false)) {
					fullPaths.push_back(v);
				} else if (FsExists(v, true)) {
					dirs.push_back(v);
				}
			}
			DedupPreserveOrder(fullPaths);
			DedupPreserveOrder(dirs);
			if (!fullPaths.empty()) {
				paths.insert(paths.end(), fullPaths.begin(), fullPaths.end());
				return true;
			}
			if (dirs.empty()) {
				return false;
			}
			bool any = false;
			for (const auto& v : values) {
				if (v.empty() || PathLike(v) || v.size() > 260) {
					continue;
				}
				// 跳过纯数字（id/size 等属性值）
				bool numeric = true;
				for (wchar_t c : v) {
					if (c < L'0' || c > L'9') {
						numeric = false;
						break;
					}
				}
				if (numeric) {
					continue;
				}
				std::wstring cur = v;
				for (;;) {
					bool joined = false;
					for (const auto& d : dirs) {
						std::wstring p;
						if (TryJoinName(d, cur, p)) {
							paths.push_back(p);
							joined = true;
							any = true;
							++joinedCount;
							break;
						}
					}
					if (joined) {
						break;
					}
					size_t comma = cur.rfind(L", ");
					if (comma == std::wstring::npos) {
						break;
					}
					cur.resize(comma);
				}
			}
			return any;
		}

		// ---------- 策略 1：Shell 视图（资源管理器窗口 + 桌面） ----------

		// 从 shell 视图取选区对象并解析为文件完整路径（CF_HDROP），
		// 若视图选区不含 CF_HDROP（如含虚拟项），回退到 IFolderView::Items 逐项取文件系统路径。
		bool PathsFromShellView(IShellView* view, std::vector<std::wstring>& paths) {
			CComPtr<IDataObject> items;
			HRESULT hr = view->GetItemObject(SVGIO_SELECTION, IID_PPV_ARGS(&items));
			if (SUCCEEDED(hr)) {
				FORMATETC fmt = { CF_HDROP, NULL, DVASPECT_CONTENT, -1, TYMED_HGLOBAL };
				STGMEDIUM stg;
				hr = items->GetData(&fmt, &stg);
				if (SUCCEEDED(hr)) {
					HDROP hDrop = static_cast<HDROP>(GlobalLock(stg.hGlobal));
					if (hDrop != NULL) {
						UINT numPaths = DragQueryFileW(hDrop, 0xFFFFFFFF, NULL, 0);

						for (UINT j = 0; j < numPaths; ++j) {
							UINT bufferSize = DragQueryFileW(hDrop, j, NULL, 0) + 1;
							std::wstring path(bufferSize, L'\0');
							DragQueryFileW(hDrop, j, &path[0], bufferSize);
							path.resize(bufferSize - 1);
							paths.push_back(path);
						}
						GlobalUnlock(stg.hGlobal);
						ReleaseStgMedium(&stg);
						return true;
					}
					ReleaseStgMedium(&stg);
				}
			}

			// 回退路径：IFolderView::Items(SVGIO_SELECTION) + IShellItemArray，
			// 取每个选中项的文件系统路径（虚拟项会被跳过）
			CComPtr<IFolderView> folderView;
			if (FAILED(view->QueryInterface(IID_PPV_ARGS(&folderView)))) {
				return false;
			}
			CComPtr<IShellItemArray> itemArray;
			if (FAILED(folderView->Items(SVGIO_SELECTION, IID_PPV_ARGS(&itemArray)))) {
				return false;
			}
			DWORD itemCount = 0;
			if (FAILED(itemArray->GetCount(&itemCount))) {
				return false;
			}
			bool any = false;
			for (DWORD j = 0; j < itemCount; ++j) {
				CComPtr<IShellItem> item;
				if (FAILED(itemArray->GetItemAt(j, &item))) {
					continue;
				}
				PWSTR displayName = NULL;
				if (SUCCEEDED(item->GetDisplayName(SIGDN_FILESYSPATH, &displayName)) && displayName) {
					paths.push_back(std::wstring(displayName));
					CoTaskMemFree(displayName);
					any = true;
				}
			}
			return any;
		}

		// 通过窗口的 IDispatch（ShellBrowser 宿主）拿到活动 shell 视图
		bool ViewFromDispatch(IDispatch* dispatch, IShellView** view) {
			CComPtr<IServiceProvider> sp;
			if (FAILED(dispatch->QueryInterface(IID_IServiceProvider, (void**)&sp))) {
				return false;
			}
			CComPtr<IShellBrowser> browser;
			if (FAILED(sp->QueryService(SID_STopLevelBrowser, IID_IShellBrowser, (void**)&browser))) {
				return false;
			}
			return SUCCEEDED(browser->QueryActiveShellView(view));
		}

		// 前台窗口是否为桌面（Progman / WorkerW / 含 SHELLDLL_DefView 的根窗口）
		bool ForegroundIsDesktop(HWND fgRoot) {
			if (!fgRoot) {
				return false;
			}
			wchar_t cls[64] = { 0 };
			GetClassNameW(fgRoot, cls, 64);
			if (wcscmp(cls, L"Progman") == 0 || wcscmp(cls, L"WorkerW") == 0) {
				return true;
			}
			return FindWindowExW(fgRoot, NULL, L"SHELLDLL_DefView", NULL) != NULL;
		}

		// 枚举最顶层的一个资源管理器文件窗口（CabinetWClass），用于前台匹配失败时兜底
		HWND FindTopExplorerWindow() {
			struct Ctx {
				HWND hwnd = NULL;
			} ctx;
			EnumWindows([](HWND hwnd, LPARAM lParam) -> BOOL {
				Ctx* c = reinterpret_cast<Ctx*>(lParam);
				if (!IsWindowVisible(hwnd)) {
					return TRUE;
				}
				DWORD pid = 0;
				GetWindowThreadProcessId(hwnd, &pid);
				if (pid == GetCurrentProcessId()) {
					return TRUE;
				}
				wchar_t cls[64];
				if (GetClassNameW(hwnd, cls, 64) == 0 || wcscmp(cls, L"CabinetWClass") != 0) {
					return TRUE;
				}
				c->hwnd = hwnd;
				return FALSE;  // 找到第一个（Z 序最顶）即停
			}, reinterpret_cast<LPARAM>(&ctx));
			return ctx.hwnd;
		}

		// 桌面视图定位（Raymond Chen 官方写法优先，VT_EMPTY 兜底）。
		// 注意：VARIANT 必须整体零初始化，保留字段带垃圾值可能让 FindWindowSW 行为异常。
		bool FindDesktopDispatch(IShellWindows* shellWindows, long* desktopHwnd,
			CComPtr<IDispatch>& deskDispatch) {
			// 官方写法：pvarLoc = VT_I4 CSIDL_DESKTOP，pvarLocRoot = VT_EMPTY
			{
				VARIANT vtLoc;
				VariantInit(&vtLoc);
				vtLoc.vt = VT_I4;
				vtLoc.lVal = CSIDL_DESKTOP;
				VARIANT vtEmpty;
				VariantInit(&vtEmpty);
				HRESULT hr = shellWindows->FindWindowSW(&vtLoc, &vtEmpty, SWC_DESKTOP,
					desktopHwnd, SWFO_NEEDDISPATCH, &deskDispatch);
				if (SUCCEEDED(hr) && hr != S_FALSE && deskDispatch) {
					Diag(L"[desktop] FindWindowSW(VT_I4 CSIDL_DESKTOP) hr=0x%08X hwnd=0x%X", hr,
						static_cast<unsigned>(*desktopHwnd));
					return true;
				}
				Diag(L"[desktop] FindWindowSW(VT_I4 CSIDL_DESKTOP) hr=0x%08X", hr);
			}
			// 兜底写法：位置传 VT_EMPTY（不按位置过滤）
			{
				VARIANT vtEmpty;
				VariantInit(&vtEmpty);
				*desktopHwnd = 0;
				deskDispatch = NULL;
				HRESULT hr = shellWindows->FindWindowSW(&vtEmpty, &vtEmpty, SWC_DESKTOP,
					desktopHwnd, SWFO_NEEDDISPATCH, &deskDispatch);
				if (SUCCEEDED(hr) && hr != S_FALSE && deskDispatch) {
					Diag(L"[desktop] FindWindowSW(VT_EMPTY) hr=0x%08X hwnd=0x%X", hr,
						static_cast<unsigned>(*desktopHwnd));
					return true;
				}
				Diag(L"[desktop] FindWindowSW(VT_EMPTY) hr=0x%08X", hr);
			}
			return false;
		}

		bool GetSelectedFilesFromShellWindows(std::vector<std::wstring>& paths) {
			ComScope com;
			if (!com.usable()) {
				Diag(L"[shell] COM init 不可用");
				return false;
			}
			CComPtr<IShellWindows> shellWindows;
			if (FAILED(shellWindows.CoCreateInstance(CLSID_ShellWindows))) {
				Diag(L"[shell] CoCreateInstance(CLSID_ShellWindows) 失败");
				return false;
			}
			long count = 0;
			shellWindows->get_Count(&count);
			HWND foregroundWindow = GetForegroundWindow();
			HWND foregroundRoot = foregroundWindow ? GetAncestor(foregroundWindow, GA_ROOT) : NULL;

			// 先收集所有 shell 窗口的 (根 HWND, dispatch)，再决定目标窗口：
			// 1) 前台窗口精确匹配；2) 前台是桌面 → 桌面视图；
			// 3) 兜底：Z 序最顶层 CabinetWClass 窗口匹配。
			// 选区读取发生在热键回调异步链路之后，前台窗口可能已经变化
			//（Win10 上弹窗隐藏/前台切换更频繁），严格等值匹配会拿不到窗口。
			struct Entry {
				HWND hwnd;
				CComPtr<IDispatch> dispatch;
				bool isDesktop;
			};
			std::vector<Entry> entries;
			for (long i = 0; i < count; ++i) {
				VARIANT index;
				index.vt = VT_I4;
				index.lVal = i;

				CComPtr<IDispatch> dispatch;
				if (!SUCCEEDED(shellWindows->Item(index, &dispatch)) || !dispatch) {
					continue;
				}
				//webBrowser用于获取shellwindow的hwnd
				CComPtr<IWebBrowserApp> webBrowser;
				if (!SUCCEEDED(dispatch->QueryInterface(IID_IWebBrowserApp, (void**)&webBrowser))) {
					continue;
				}
				HWND hwnd;
				HRESULT hr = webBrowser->get_HWND((SHANDLE_PTR*)&hwnd);
				if (!SUCCEEDED(hr) || !hwnd) {
					continue;
				}
				Entry e;
				e.hwnd = GetAncestor(hwnd, GA_ROOT);
				e.dispatch = dispatch;
				e.isDesktop = false;
				entries.push_back(e);
			}
			Diag(L"[shell] 枚举到 %ld 个普通 shell 窗口", count);

			// 桌面视图不在 IShellWindows 常规枚举中，需用 FindWindowSW(SWC_DESKTOP) 获取。
			// 无论当前前台是什么都先收集进来，由后续匹配规则决定是否采用。
			{
				long desktopHwnd = 0;
				CComPtr<IDispatch> deskDispatch;
				if (FindDesktopDispatch(shellWindows, &desktopHwnd, deskDispatch) && desktopHwnd) {
					Entry e;
					e.hwnd = reinterpret_cast<HWND>(static_cast<LONG_PTR>(desktopHwnd));
					e.dispatch = deskDispatch;
					e.isDesktop = true;
					entries.push_back(e);
				}
			}

			bool fgIsDesktop = ForegroundIsDesktop(foregroundRoot);
			Diag(L"[shell] fgRoot=0x%p fgIsDesktop=%d", reinterpret_cast<void*>(foregroundRoot),
				static_cast<int>(fgIsDesktop));

			// 目标窗口解析
			CComPtr<IDispatch> target;
			if (foregroundRoot) {
				// 1) 精确匹配（资源管理器窗口 / 桌面 Progman）
				for (auto& e : entries) {
					if (e.hwnd == foregroundRoot) {
						target = e.dispatch;
						break;
					}
				}
				// 2) 前台是桌面（WorkerW 等根窗口与 Progman hwnd 不同，按"是否桌面"归类匹配）
				if (!target && fgIsDesktop) {
					for (auto& e : entries) {
						if (e.isDesktop) {
							target = e.dispatch;
							break;
						}
					}
				}
			}
			if (!target) {
				// 兜底 1：前台窗口类名是资源管理器但根 HWND 匹配失败时，
				// 用最顶层资源管理器窗口的根 HWND 匹配
				HWND topExplorer = FindTopExplorerWindow();
				if (topExplorer) {
					HWND topRoot = GetAncestor(topExplorer, GA_ROOT);
					for (auto& e : entries) {
						if (!e.isDesktop && e.hwnd == topRoot) {
							target = e.dispatch;
							break;
						}
					}
				}
			}
			if (!target) {
				// 兜底 2：只有一个普通资源管理器 shell 窗口时直接采用它
				//（桌面条目不参与此兜底，避免 DOPUS 等第三方窗口场景误取桌面）
				int nonDesktop = 0;
				Entry* only = NULL;
				for (auto& e : entries) {
					if (!e.isDesktop) {
						only = &e;
						++nonDesktop;
					}
				}
				if (nonDesktop == 1 && only) {
					target = only->dispatch;
				}
			}

			if (!target) {
				Diag(L"[shell] 未匹配到目标窗口");
				return false;
			}
			CComPtr<IShellView> view;
			if (!ViewFromDispatch(target, &view)) {
				Diag(L"[shell] 取活动 shell 视图失败（QueryService/QueryActiveShellView）");
				return false;
			}
			bool ok = PathsFromShellView(view, paths);
			Diag(L"[shell] PathsFromShellView=%d 取到 %u 个路径", static_cast<int>(ok),
				static_cast<unsigned>(paths.size()));
			return ok;
		}

		// ---------- 策略 2：Directory Opus（官方 dopusrt.exe 接口） ----------

		bool ReadFileAsWideString(const std::wstring& file, std::wstring& out) {
			HANDLE h = CreateFileW(file.c_str(), GENERIC_READ, FILE_SHARE_READ, NULL,
				OPEN_EXISTING, 0, NULL);
			if (h == INVALID_HANDLE_VALUE) {
				return false;
			}
			std::string data;
			char buf[4096];
			DWORD rd = 0;
			while (ReadFile(h, buf, sizeof(buf), &rd, NULL) && rd > 0) {
				data.append(buf, rd);
			}
			CloseHandle(h);
			if (data.empty()) {
				return false;
			}
			const char* p = data.data();
			int n = static_cast<int>(data.size());
			// 识别 BOM：UTF-16LE / UTF-8，否则按 UTF-8 处理
			bool utf16 = false;
			int skip = 0;
			if (n >= 2 && static_cast<unsigned char>(p[0]) == 0xFF &&
				static_cast<unsigned char>(p[1]) == 0xFE) {
				utf16 = true;
				skip = 2;
			} else if (n >= 3 && static_cast<unsigned char>(p[0]) == 0xEF &&
				static_cast<unsigned char>(p[1]) == 0xBB &&
				static_cast<unsigned char>(p[2]) == 0xBF) {
				skip = 3;
			}
			if (utf16) {
				int len = (n - skip) / 2;
				if (len <= 0) {
					return false;
				}
				out.assign(reinterpret_cast<const wchar_t*>(p + skip), len);
				return true;
			}
			int need = MultiByteToWideChar(CP_UTF8, 0, p + skip, n - skip, NULL, 0);
			if (need <= 0) {
				return false;
			}
			out.resize(need);
			MultiByteToWideChar(CP_UTF8, 0, p + skip, n - skip, &out[0], need);
			return true;
		}

		// 极简 XML 属性值扫描：提取所有 attr="value" / attr='value' 的 value。
		// DOPUS listsel/paths 输出的 XML 属性名随版本可能不同，这里不做结构化解析，
		// 只收集全部属性值，交由 ResolveItemsFromValues 按"路径/名字"分类并验证存在性。
		void ExtractXmlAttrValues(const std::wstring& xml, std::vector<std::wstring>& values) {
			size_t i = 0;
			while (i < xml.size()) {
				if (xml[i] != L'=') {
					++i;
					continue;
				}
				size_t j = i + 1;
				while (j < xml.size() &&
					(xml[j] == L' ' || xml[j] == L'\t' || xml[j] == L'\r' || xml[j] == L'\n')) {
					++j;
				}
				if (j >= xml.size()) {
					break;
				}
				wchar_t q = xml[j];
				if (q != L'"' && q != L'\'') {
					++i;
					continue;
				}
				size_t k = xml.find(q, j + 1);
				if (k == std::wstring::npos) {
					break;
				}
				values.push_back(xml.substr(j + 1, k - j - 1));
				i = k + 1;
			}
		}

		// 前台进程是否 dopus.exe，并顺带返回 dopusrt.exe 完整路径
		bool LocateDopusRt(HWND fgRoot, std::wstring& dopusRtPath) {
			if (!fgRoot) {
				return false;
			}
			DWORD pid = 0;
			GetWindowThreadProcessId(fgRoot, &pid);
			if (!pid || pid == GetCurrentProcessId()) {
				return false;
			}
			wchar_t exe[MAX_PATH] = { 0 };
			DWORD sz = MAX_PATH;
			HANDLE h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid);
			if (!h) {
				return false;
			}
			BOOL ok = QueryFullProcessImageNameW(h, 0, exe, &sz);
			CloseHandle(h);
			if (!ok || sz == 0) {
				return false;
			}
			std::wstring exePath(exe, sz);
			for (auto& c : exePath) {
				c = static_cast<wchar_t>(towlower(c));
			}
			size_t slash = exePath.find_last_of(L"\\/");
			if (slash == std::wstring::npos) {
				return false;
			}
			if (exePath.substr(slash + 1) != L"dopus.exe") {
				return false;
			}
			// 用未小写化的原始路径拼 dopusrt.exe
			wchar_t exeRaw[MAX_PATH] = { 0 };
			DWORD szRaw = MAX_PATH;
			h = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid);
			if (!h) {
				return false;
			}
			ok = QueryFullProcessImageNameW(h, 0, exeRaw, &szRaw);
			CloseHandle(h);
			if (!ok || szRaw == 0) {
				return false;
			}
			std::wstring rawPath(exeRaw, szRaw);
			size_t rawSlash = rawPath.find_last_of(L"\\/");
			if (rawSlash == std::wstring::npos) {
				return false;
			}
			dopusRtPath = rawPath.substr(0, rawSlash) + L"\\dopusrt.exe";
			return FsExists(dopusRtPath, false);
		}

		bool RunDopusRt(const std::wstring& dopusRt, const std::wstring& args) {
			std::wstring cmdline = L"\"" + dopusRt + L"\" " + args;
			std::vector<wchar_t> cmdBuf(cmdline.begin(), cmdline.end());
			cmdBuf.push_back(L'\0');
			STARTUPINFOW si = { 0 };
			si.cb = sizeof(si);
			PROCESS_INFORMATION pi = { 0 };
			if (!CreateProcessW(NULL, cmdBuf.data(), NULL, NULL, FALSE, CREATE_NO_WINDOW,
				NULL, NULL, &si, &pi)) {
				return false;
			}
			WaitForSingleObject(pi.hProcess, 4000);
			CloseHandle(pi.hThread);
			CloseHandle(pi.hProcess);
			return true;
		}

		bool GetSelectedFilesFromDopus(HWND fgRoot, std::vector<std::wstring>& paths) {
			std::wstring dopusRt;
			if (!LocateDopusRt(fgRoot, dopusRt)) {
				return false;
			}
			Diag(L"[dopus] dopusrt=%s", dopusRt.c_str());
			wchar_t tmpDir[MAX_PATH] = { 0 };
			if (!GetTempPathW(MAX_PATH, tmpDir)) {
				return false;
			}
			wchar_t tmpFile[MAX_PATH] = { 0 };
			if (!GetTempFileNameW(tmpDir, L"ccl", 0, tmpFile)) {
				return false;
			}
			std::wstring tmpFileStr(tmpFile);
			bool succeed = false;
			// 标签页参数 0 = 最近活动的 lister 当前标签页（官方语义，正好对应前台窗口）
			if (RunDopusRt(dopusRt, L"/info \"" + tmpFileStr + L"\",listsel,0")) {
				std::wstring xml;
				if (ReadFileAsWideString(tmpFileStr, xml)) {
					std::vector<std::wstring> values;
					ExtractXmlAttrValues(xml, values);
					int joined = 0;
					succeed = ResolveItemsFromValues(values, paths, joined);
					Diag(L"[dopus] listsel 解析=%d", static_cast<int>(succeed));
					if (!succeed) {
						// listsel 只含文件名时，再取 paths（全部标签页路径）补充目录候选
						if (RunDopusRt(dopusRt, L"/info \"" + tmpFileStr + L"\",paths")) {
							std::wstring xml2;
							if (ReadFileAsWideString(tmpFileStr, xml2)) {
								ExtractXmlAttrValues(xml2, values);
								succeed = ResolveItemsFromValues(values, paths, joined);
							}
						}
						Diag(L"[dopus] 补充 paths 后=%d", static_cast<int>(succeed));
					}
				} else {
					Diag(L"[dopus] listsel 输出文件读取失败");
				}
			} else {
				Diag(L"[dopus] dopusrt 进程启动失败");
			}
			DeleteFileW(tmpFileStr.c_str());
			return succeed;
		}

		// ---------- 策略 3：Arke 官方集成 API（WM_COPYDATA） ----------
		// Arke 文档 docs/integration.md：向窗口类名 ArkeWindow 的窗口发送 WM_COPYDATA，
		// dwData=0x454B5241（"ARKE"），数据为 UTF-8 JSON；回复以同样的 WM_COPYDATA
		// 发回发送方窗口。请求 {"v":1,"cmd":"state","selection":true} 的回复里，
		// active 窗格的 selection 就是完整路径数组。

		// 极简 JSON 解析（对象/数组/字符串/布尔/数字，含 \uXXXX 转义）
		struct JsonValue {
			enum Type { Null, Bool, Num, Str, Arr, Obj };
			Type type = Null;
			bool b = false;
			std::string str;
			std::vector<JsonValue> arr;
			std::vector<std::pair<std::string, JsonValue>> obj;

			const JsonValue* get(const char* key) const {
				if (type != Obj) {
					return NULL;
				}
				for (const auto& kv : obj) {
					if (kv.first == key) {
						return &kv.second;
					}
				}
				return NULL;
			}
		};

		struct JsonParser {
			const char* p;
			const char* end;

			bool parse(const std::string& text, JsonValue& out) {
				p = text.data();
				end = text.data() + text.size();
				return parseValue(out) && skipWs();
			}

			bool skipWs() {
				while (p < end && (*p == ' ' || *p == '\t' || *p == '\r' || *p == '\n')) {
					++p;
				}
				return true;
			}

			bool parseValue(JsonValue& v) {
				skipWs();
				if (p >= end) {
					return false;
				}
				char c = *p;
				if (c == '{') {
					return parseObj(v);
				}
				if (c == '[') {
					return parseArr(v);
				}
				if (c == '"') {
					v.type = JsonValue::Str;
					return parseStr(v.str);
				}
				if (c == 't' || c == 'f') {
					v.type = JsonValue::Bool;
					if (end - p >= 4 && strncmp(p, "true", 4) == 0) {
						v.b = true;
						p += 4;
						return true;
					}
					if (end - p >= 5 && strncmp(p, "false", 5) == 0) {
						v.b = false;
						p += 5;
						return true;
					}
					return false;
				}
				if (c == 'n') {
					if (end - p >= 4 && strncmp(p, "null", 4) == 0) {
						v.type = JsonValue::Null;
						p += 4;
						return true;
					}
					return false;
				}
				v.type = JsonValue::Num;
				const char* s = p;
				while (p < end && ((*p >= '0' && *p <= '9') || *p == '-' || *p == '+' ||
					*p == '.' || *p == 'e' || *p == 'E')) {
					++p;
				}
				return p > s;
			}

			bool parseObj(JsonValue& v) {
				v.type = JsonValue::Obj;
				++p;  // {
				skipWs();
				if (p < end && *p == '}') {
					++p;
					return true;
				}
				for (;;) {
					skipWs();
					if (p >= end || *p != '"') {
						return false;
					}
					std::string key;
					if (!parseStr(key)) {
						return false;
					}
					skipWs();
					if (p >= end || *p != ':') {
						return false;
					}
					++p;
					JsonValue val;
					if (!parseValue(val)) {
						return false;
					}
					v.obj.push_back({ key, val });
					skipWs();
					if (p < end && *p == ',') {
						++p;
						continue;
					}
					if (p < end && *p == '}') {
						++p;
						return true;
					}
					return false;
				}
			}

			bool parseArr(JsonValue& v) {
				v.type = JsonValue::Arr;
				++p;  // [
				skipWs();
				if (p < end && *p == ']') {
					++p;
					return true;
				}
				for (;;) {
					JsonValue val;
					if (!parseValue(val)) {
						return false;
					}
					v.arr.push_back(val);
					skipWs();
					if (p < end && *p == ',') {
						++p;
						continue;
					}
					if (p < end && *p == ']') {
						++p;
						return true;
					}
					return false;
				}
			}

			bool parseStr(std::string& out) {
				++p;  // 引号
				out.clear();
				while (p < end) {
					char c = *p++;
					if (c == '"') {
						return true;
					}
					if (c == '\\') {
						if (p >= end) {
							return false;
						}
						char e = *p++;
						switch (e) {
							case '"': out += '"'; break;
							case '\\': out += '\\'; break;
							case '/': out += '/'; break;
							case 'b': out += '\b'; break;
							case 'f': out += '\f'; break;
							case 'n': out += '\n'; break;
							case 'r': out += '\r'; break;
							case 't': out += '\t'; break;
							case 'u': {
								if (end - p < 4) {
									return false;
								}
								unsigned code = 0;
								for (int i = 0; i < 4; ++i) {
									char h = *p++;
									code <<= 4;
									if (h >= '0' && h <= '9') {
										code |= static_cast<unsigned>(h - '0');
									} else if (h >= 'a' && h <= 'f') {
										code |= static_cast<unsigned>(h - 'a' + 10);
									} else if (h >= 'A' && h <= 'F') {
										code |= static_cast<unsigned>(h - 'A' + 10);
									} else {
										return false;
									}
								}
								if (code >= 0xD800 && code <= 0xDBFF && end - p >= 6 &&
									p[0] == '\\' && p[1] == 'u') {
									p += 2;
									unsigned lo = 0;
									for (int i = 0; i < 4; ++i) {
										char h = *p++;
										lo <<= 4;
										if (h >= '0' && h <= '9') {
											lo |= static_cast<unsigned>(h - '0');
										} else if (h >= 'a' && h <= 'f') {
											lo |= static_cast<unsigned>(h - 'a' + 10);
										} else if (h >= 'A' && h <= 'F') {
											lo |= static_cast<unsigned>(h - 'A' + 10);
										} else {
											return false;
										}
									}
									code = 0x10000 + ((code - 0xD800) << 10) + (lo - 0xDC00);
								}
								if (code < 0x80) {
									out += static_cast<char>(code);
								} else if (code < 0x800) {
									out += static_cast<char>(0xC0 | (code >> 6));
									out += static_cast<char>(0x80 | (code & 0x3F));
								} else if (code < 0x10000) {
									out += static_cast<char>(0xE0 | (code >> 12));
									out += static_cast<char>(0x80 | ((code >> 6) & 0x3F));
									out += static_cast<char>(0x80 | (code & 0x3F));
								} else {
									out += static_cast<char>(0xF0 | (code >> 18));
									out += static_cast<char>(0x80 | ((code >> 12) & 0x3F));
									out += static_cast<char>(0x80 | ((code >> 6) & 0x3F));
									out += static_cast<char>(0x80 | (code & 0x3F));
								}
								break;
							}
							default:
								return false;
						}
					} else {
						out += c;
					}
				}
				return false;
			}
		};

		// WM_COPYDATA 回复接收窗口
		struct ArkeReplySlot {
			std::string reply;
		};

		LRESULT CALLBACK ArkeReplyWndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam) {
			if (msg == WM_COPYDATA) {
				COPYDATASTRUCT* cds = reinterpret_cast<COPYDATASTRUCT*>(lParam);
				if (cds && cds->dwData == 0x454B5241 && cds->lpData && cds->cbData > 0 &&
					cds->cbData < 8 * 1024 * 1024) {
					auto* slot = reinterpret_cast<ArkeReplySlot*>(
						GetWindowLongPtrW(hwnd, GWLP_USERDATA));
					if (slot) {
						slot->reply.assign(reinterpret_cast<const char*>(cds->lpData),
							cds->cbData);
					}
					return TRUE;
				}
			}
			return DefWindowProcW(hwnd, msg, wParam, lParam);
		}

		// 前台（或最顶层）是否 Arke 窗口
		HWND FindArkeWindow(HWND fgRoot) {
			wchar_t cls[64] = { 0 };
			if (fgRoot) {
				GetClassNameW(fgRoot, cls, 64);
				if (wcscmp(cls, L"ArkeWindow") == 0) {
					return fgRoot;
				}
			}
			struct Ctx {
				HWND hwnd = NULL;
			} ctx;
			EnumWindows([](HWND hwnd, LPARAM lParam) -> BOOL {
				Ctx* c = reinterpret_cast<Ctx*>(lParam);
				if (!IsWindowVisible(hwnd)) {
					return TRUE;
				}
				wchar_t cl[64];
				if (GetClassNameW(hwnd, cl, 64) == 0 || wcscmp(cl, L"ArkeWindow") != 0) {
					return TRUE;
				}
				c->hwnd = hwnd;
				return FALSE;
			}, reinterpret_cast<LPARAM>(&ctx));
			return ctx.hwnd;
		}

		// 收集 state 回复里的选中路径：优先 active 窗口 → active 标签 → active 窗格；
		// 若 active 窗格没有选中项，退而收集全部窗格的选中路径。
		void CollectArkeSelection(const JsonValue& root, std::vector<std::wstring>& paths) {
			const JsonValue* windows = root.get("windows");
			if (!windows || windows->type != JsonValue::Arr) {
				return;
			}
			std::vector<std::wstring> fallback;
			bool fromActive = false;
			for (const auto& w : windows->arr) {
				const JsonValue* act = w.get("active");
				bool wActive = act && act->type == JsonValue::Bool && act->b;
				const JsonValue* tabs = w.get("tabs");
				if (!tabs || tabs->type != JsonValue::Arr) {
					continue;
				}
				for (const auto& t : tabs->arr) {
					const JsonValue* tact = t.get("active");
					bool tActive = tact && tact->type == JsonValue::Bool && tact->b;
					const JsonValue* panes = t.get("panes");
					if (!panes || panes->type != JsonValue::Arr) {
						continue;
					}
					for (const auto& pn : panes->arr) {
						const JsonValue* pact = pn.get("active");
						bool pActive = pact && pact->type == JsonValue::Bool && pact->b;
						const JsonValue* loc = pn.get("location");
						const JsonValue* kind = loc ? loc->get("kind") : NULL;
						if (!kind || kind->type != JsonValue::Str || kind->str != "folder") {
							continue;
						}
						const JsonValue* sel = pn.get("selection");
						if (!sel || sel->type != JsonValue::Arr) {
							continue;
						}
						for (const auto& item : sel->arr) {
							if (item.type != JsonValue::Str) {
								continue;
							}
							std::wstring path;
							if (!Utf8ToWide(item.str, path) || path.empty()) {
								continue;
							}
							if (wActive && tActive && pActive) {
								paths.push_back(path);
								fromActive = true;
							} else {
								fallback.push_back(path);
							}
						}
					}
				}
			}
			if (!fromActive && !fallback.empty()) {
				paths.insert(paths.end(), fallback.begin(), fallback.end());
			}
		}

		bool GetSelectedFilesFromArke(HWND fgRoot, std::vector<std::wstring>& paths) {
			HWND target = FindArkeWindow(fgRoot);
			if (!target) {
				return false;
			}
			Diag(L"[arke] 目标窗口 0x%p", reinterpret_cast<void*>(target));

			HINSTANCE hInst = GetModuleHandleW(NULL);
			WNDCLASSW wc = { 0 };
			wc.lpfnWndProc = ArkeReplyWndProc;
			wc.hInstance = hInst;
			wc.lpszClassName = L"CclArkeReplyWnd";
			RegisterClassW(&wc);  // 已注册时报错，忽略

			ArkeReplySlot slot;
			HWND self = CreateWindowExW(0, wc.lpszClassName, L"", 0, 0, 0, 0, 0,
				HWND_MESSAGE, NULL, hInst, NULL);
			if (!self) {
				Diag(L"[arke] 回复窗口创建失败");
				return false;
			}
			SetWindowLongPtrW(self, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(&slot));

			const char request[] = "{\"v\":1,\"cmd\":\"state\",\"selection\":true}";
			COPYDATASTRUCT cds = { 0 };
			cds.dwData = 0x454B5241;  // "ARKE"
			cds.cbData = sizeof(request) - 1;
			cds.lpData = const_cast<char*>(request);
			DWORD_PTR result = 0;
			bool ok = SendMessageTimeoutW(target, WM_COPYDATA, reinterpret_cast<WPARAM>(self),
				reinterpret_cast<LPARAM>(&cds), SMTO_ABORTIFHUNG, 5000,
				&result) != 0;
			DestroyWindow(self);
			if (!ok || slot.reply.empty()) {
				Diag(L"[arke] WM_COPYDATA ok=%d 回复字节数=%u", static_cast<int>(ok),
					static_cast<unsigned>(slot.reply.size()));
				return false;
			}

			JsonValue root;
			JsonParser parser;
			if (!parser.parse(slot.reply, root)) {
				Diag(L"[arke] 回复 JSON 解析失败");
				return false;
			}
			size_t before = paths.size();
			CollectArkeSelection(root, paths);
			// 只保留真实存在的路径
			paths.erase(std::remove_if(paths.begin() + before, paths.end(),
				[](const std::wstring& p) {
					return !(FsExists(p, false) || FsExists(p, true));
				}), paths.end());
			bool succeed = paths.size() > before;
			Diag(L"[arke] state 解析=%d 取到 %u 个路径", static_cast<int>(succeed),
				static_cast<unsigned>(paths.size() - before));
			return succeed;
		}

		// ---------- 策略 4：UIA 通用（桌面兜底 / 其他支持 UIA 的文件管理器） ----------

		bool ElementName(IUIAutomationElement* el, std::wstring& name) {
			BStrGuard b;
			if (FAILED(el->get_CurrentName(&b.p)) || !b.p) {
				return false;
			}
			UINT len = SysStringLen(b.p);
			if (len == 0) {
				return false;
			}
			name.assign(b.p, len);
			return true;
		}

		bool ElementIsSelected(IUIAutomationElement* el) {
			VARIANT v;
			VariantInit(&v);
			bool sel = false;
			if (SUCCEEDED(el->GetCurrentPropertyValue(UIA_SelectionItemIsSelectedPropertyId, &v))) {
				sel = (v.vt == VT_BOOL && v.boolVal == VARIANT_TRUE);
				VariantClear(&v);
			}
			return sel;
		}

		// 已知桌面文件夹（用户桌面 + 公共桌面），供桌面 UIA 兜底拼接
		void KnownDesktopDirs(std::vector<std::wstring>& dirs) {
			static const KNOWNFOLDERID ids[] = { FOLDERID_Desktop, FOLDERID_PublicDesktop };
			for (const auto& id : ids) {
				PWSTR p = NULL;
				if (SUCCEEDED(SHGetKnownFolderPath(id, 0, NULL, &p)) && p) {
					dirs.push_back(std::wstring(p));
					CoTaskMemFree(p);
				}
			}
		}

		bool GetSelectedFilesViaUIA(HWND fgRoot, std::vector<std::wstring>& paths) {
			if (!fgRoot) {
				return false;
			}
			ComScope com;
			if (!com.usable()) {
				Diag(L"[uia] COM init 不可用");
				return false;
			}
			CComPtr<IUIAutomation> uia;
			if (FAILED(uia.CoCreateInstance(CLSID_CUIAutomation)) || !uia) {
				Diag(L"[uia] CoCreateInstance(CUIAutomation) 失败");
				return false;
			}
			CComPtr<IUIAutomationElement> winEl;
			if (FAILED(uia->ElementFromHandle(fgRoot, &winEl)) || !winEl) {
				Diag(L"[uia] ElementFromHandle 失败");
				return false;
			}

			VARIANT vtTrue;
			VariantInit(&vtTrue);
			vtTrue.vt = VT_BOOL;
			vtTrue.boolVal = VARIANT_TRUE;

			std::vector<std::wstring> names;

			// A) 选区容器：支持 SelectionPattern 的元素直接给出全部选中项
			{
				CComPtr<IUIAutomationCondition> cond;
				if (SUCCEEDED(uia->CreatePropertyCondition(UIA_IsSelectionPatternAvailablePropertyId, vtTrue, &cond)) && cond) {
					CComPtr<IUIAutomationElement> container;
					if (SUCCEEDED(winEl->FindFirst(TreeScope_Descendants, cond, &container)) && container) {
						CComPtr<IUIAutomationSelectionPattern> sel;
						if (SUCCEEDED(container->GetCurrentPatternAs(UIA_SelectionPatternId, IID_IUIAutomationSelectionPattern, (void**)&sel)) && sel) {
							CComPtr<IUIAutomationElementArray> arr;
							if (SUCCEEDED(sel->GetCurrentSelection(&arr)) && arr) {
								int n = 0;
								arr->get_Length(&n);
								for (int i = 0; i < n && i < 512; ++i) {
									CComPtr<IUIAutomationElement> it;
									if (FAILED(arr->GetElement(i, &it)) || !it) {
										continue;
									}
									std::wstring nm;
									if (ElementName(it, nm)) {
										names.push_back(nm);
									}
								}
							}
						}
					}
				}
			}

			// B) 兜底：找第一个 IsSelected=TRUE 的列表项，沿兄弟链收集全部选中项
			//（部分应用不暴露 SelectionPattern 容器，只给每个 item 的 SelectionItemPattern）
			if (names.empty()) {
				CComPtr<IUIAutomationCondition> cond;
				if (SUCCEEDED(uia->CreatePropertyCondition(UIA_SelectionItemIsSelectedPropertyId, vtTrue, &cond)) && cond) {
					CComPtr<IUIAutomationElement> firstSel;
					if (SUCCEEDED(winEl->FindFirst(TreeScope_Descendants, cond, &firstSel)) && firstSel) {
						CComPtr<IUIAutomationTreeWalker> walker;
						if (SUCCEEDED(uia->get_ControlViewWalker(&walker)) && walker) {
							std::wstring nm;
							if (ElementName(firstSel, nm)) {
								names.push_back(nm);
							}
							// 向前收集
							CComPtr<IUIAutomationElement> cur;
							if (SUCCEEDED(walker->GetPreviousSiblingElement(firstSel, &cur))) {
								for (int step = 0; cur && step < 1024; ++step) {
									if (ElementIsSelected(cur)) {
										std::wstring n2;
										if (ElementName(cur, n2)) {
											names.insert(names.begin(), n2);
										}
									}
									CComPtr<IUIAutomationElement> prev;
									if (FAILED(walker->GetPreviousSiblingElement(cur, &prev))) {
										break;
									}
									cur = prev;
								}
							}
							// 向后收集
							if (SUCCEEDED(walker->GetNextSiblingElement(firstSel, &cur))) {
								for (int step = 0; cur && step < 1024; ++step) {
									if (ElementIsSelected(cur)) {
										std::wstring n2;
										if (ElementName(cur, n2)) {
											names.push_back(n2);
										}
									}
									CComPtr<IUIAutomationElement> next;
									if (FAILED(walker->GetNextSiblingElement(cur, &next))) {
										break;
									}
									cur = next;
								}
							}
						}
					}
				}
			}
			Diag(L"[uia] 选中项名字 %u 个", static_cast<unsigned>(names.size()));
			if (names.empty()) {
				return false;
			}

			// 目录候选：窗口内所有 ValuePattern 值中形如路径的（地址栏/路径编辑框）+ 窗口标题
			std::vector<std::wstring> dirs;
			{
				CComPtr<IUIAutomationCondition> cond;
				if (SUCCEEDED(uia->CreatePropertyCondition(UIA_IsValuePatternAvailablePropertyId, vtTrue, &cond)) && cond) {
					CComPtr<IUIAutomationElementArray> arr;
					if (SUCCEEDED(winEl->FindAll(TreeScope_Descendants, cond, &arr)) && arr) {
						int n = 0;
						arr->get_Length(&n);
						for (int i = 0; i < n && i < 256; ++i) {
							CComPtr<IUIAutomationElement> it;
							if (FAILED(arr->GetElement(i, &it)) || !it) {
								continue;
							}
							CComPtr<IUIAutomationValuePattern> vp;
							if (FAILED(it->GetCurrentPatternAs(UIA_ValuePatternId, IID_IUIAutomationValuePattern, (void**)&vp)) || !vp) {
								continue;
							}
							BStrGuard val;
							if (FAILED(vp->get_CurrentValue(&val.p)) || !val.p) {
								continue;
							}
							std::wstring v(val.p, SysStringLen(val.p));
							if (PathLike(v) && FsExists(v, true)) {
								dirs.push_back(v);
							}
						}
					}
				}
			}
			{
				wchar_t title[512] = { 0 };
				int tl = GetWindowTextW(fgRoot, title, 512);
				if (tl > 0) {
					std::wstring t(title, tl);
					if (PathLike(t) && FsExists(t, true)) {
						dirs.push_back(t);
					}
					size_t sep = t.find(L" - ");
					while (sep != std::wstring::npos) {
						std::wstring left = t.substr(0, sep);
						std::wstring right = t.substr(sep + 3);
						if (PathLike(left) && FsExists(left, true)) {
							dirs.push_back(left);
						}
						if (PathLike(right) && FsExists(right, true)) {
							dirs.push_back(right);
						}
						sep = t.find(L" - ", sep + 3);
					}
				}
			}
			// 桌面场景：窗口内没有路径栏，改用已知桌面文件夹（用户 + 公共）
			if (dirs.empty() && ForegroundIsDesktop(fgRoot)) {
				KnownDesktopDirs(dirs);
				Diag(L"[uia] 桌面兜底：已知桌面文件夹 %u 个", static_cast<unsigned>(dirs.size()));
			}

			std::vector<std::wstring> values = names;
			values.insert(values.end(), dirs.begin(), dirs.end());
			int joined = 0;
			bool succeed = ResolveItemsFromValues(values, paths, joined);
			Diag(L"[uia] 拼接结果=%d 拼上 %d 个", static_cast<int>(succeed), joined);
			return succeed;
		}
	}

	bool GetSelectedFiles(std::string& fileList) {
		g_diag.clear();
		std::vector<std::wstring> paths;
		HWND foregroundHwnd = GetForegroundWindow();
		HWND fgRoot = foregroundHwnd ? GetAncestor(foregroundHwnd, GA_ROOT) : NULL;
		wchar_t cls[64] = { 0 };
		if (fgRoot) {
			GetClassNameW(fgRoot, cls, 64);
		}
		wchar_t exeName[MAX_PATH] = { 0 };
		{
			DWORD pid = 0;
			if (fgRoot) {
				GetWindowThreadProcessId(fgRoot, &pid);
			}
			HANDLE h = pid ? OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, pid) : NULL;
			if (h) {
				wchar_t exe[MAX_PATH] = { 0 };
				DWORD sz = MAX_PATH;
				if (QueryFullProcessImageNameW(h, 0, exe, &sz) && sz > 0) {
					std::wstring full(exe, sz);
					size_t slash = full.find_last_of(L"\\/");
					if (slash != std::wstring::npos) {
						wcsncpy(exeName, full.c_str() + slash + 1, MAX_PATH - 1);
					}
				}
				CloseHandle(h);
			}
		}
		Diag(L"前台=0x%p root=0x%p 类名=%s 进程=%s", reinterpret_cast<void*>(foregroundHwnd),
			reinterpret_cast<void*>(fgRoot), cls, exeName[0] ? exeName : L"?");

		// 四层策略依次尝试：
		// 1) Shell 视图：资源管理器窗口 + 桌面（IShellWindows / SWC_DESKTOP）
		bool succeed = GetSelectedFilesFromShellWindows(paths);
		// 2) Directory Opus：官方 dopusrt.exe /info listsel 接口
		if (!succeed) {
			succeed = GetSelectedFilesFromDopus(fgRoot, paths);
		}
		// 3) Arke：官方集成 API（WM_COPYDATA → state/selection，返回完整路径）
		if (!succeed) {
			succeed = GetSelectedFilesFromArke(fgRoot, paths);
		}
		// 4) UIA 通用：桌面兜底（图标名 + 已知桌面文件夹）及其他支持 UIA 的文件管理器
		if (!succeed) {
			succeed = GetSelectedFilesViaUIA(fgRoot, paths);
		}

		DedupPreserveOrder(paths);
		for (const auto& path : paths) {
			fileList += Utf8FromUtf16(path.c_str()) + ";";
		}
		DiagFlush(succeed, paths.size());
		return succeed;
	}

}  // namespace clipshare_clipboard_listener
