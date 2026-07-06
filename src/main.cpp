#include <windows.h>
#include <objbase.h>
#include <oleauto.h>
#include <ocidl.h>
#include <tlhelp32.h>

#include <algorithm>
#include <atomic>
#include <chrono>
#include <cwctype>
#include <iomanip>
#include <iostream>
#include <map>
#include <memory>
#include <optional>
#include <sstream>
#include <string>
#include <thread>
#include <vector>

namespace {

std::atomic_bool g_running{true};

// Visual Studio 2026 dte80a.olb manifest:
// _dispBuildEvents = {1926364e-6b90-46cb-a44d-8a80fb11acd9}
constexpr IID DIID_DispBuildEvents = {
    0x1926364e,
    0x6b90,
    0x46cb,
    {0xa4, 0x4d, 0x8a, 0x80, 0xfb, 0x11, 0xac, 0xd9}
};

template <typename T>
class ComPtr {
public:
    /**
     * Creates an empty COM smart pointer that owns no interface.
     * 创建一个空的 COM 智能指针，不持有任何接口。
     */
    ComPtr() = default;
    /**
     * Takes ownership of an already AddRef-owned COM interface pointer.
     * 接管一个已经持有引用计数的 COM 接口指针。
     */
    explicit ComPtr(T* ptr) : ptr_(ptr) {}
    ComPtr(const ComPtr&) = delete;
    ComPtr& operator=(const ComPtr&) = delete;

    /**
     * Transfers ownership from another ComPtr without changing COM ref counts.
     * 从另一个 ComPtr 转移所有权，不改变 COM 引用计数。
     */
    ComPtr(ComPtr&& other) noexcept : ptr_(other.ptr_) {
        other.ptr_ = nullptr;
    }

    /**
     * Releases the current interface and takes ownership from another ComPtr.
     * 释放当前接口，并从另一个 ComPtr 接管所有权。
     */
    ComPtr& operator=(ComPtr&& other) noexcept {
        if (this != &other) {
            reset();
            ptr_ = other.ptr_;
            other.ptr_ = nullptr;
        }
        return *this;
    }

    /**
     * Releases the owned interface when the smart pointer goes out of scope.
     * 在智能指针离开作用域时释放其持有的接口。
     */
    ~ComPtr() {
        reset();
    }

    /**
     * Returns the raw interface pointer without transferring ownership.
     * 返回原始接口指针，但不转移所有权。
     */
    T* get() const {
        return ptr_;
    }

    /**
     * Releases the current pointer and returns an output slot for COM APIs.
     * 释放当前指针，并返回供 COM API 写入结果的输出地址。
     */
    T** put() {
        reset();
        return &ptr_;
    }

    /**
     * Provides member access to the owned COM interface.
     * 提供对所持有 COM 接口成员的访问。
     */
    T* operator->() const {
        return ptr_;
    }

    /**
     * Reports whether this smart pointer currently owns an interface.
     * 判断当前智能指针是否持有有效接口。
     */
    explicit operator bool() const {
        return ptr_ != nullptr;
    }

    /**
     * Releases the current interface and optionally takes ownership of another.
     * 释放当前接口，并可选择接管另一个接口指针。
     */
    void reset(T* ptr = nullptr) {
        if (ptr_) {
            ptr_->Release();
        }
        ptr_ = ptr;
    }

    /**
     * Returns the owned interface and clears this ComPtr without releasing it.
     * 返回持有的接口并清空当前 ComPtr，但不调用 Release。
     */
    T* detach() {
        T* result = ptr_;
        ptr_ = nullptr;
        return result;
    }

private:
    T* ptr_ = nullptr;
};

/**
 * Formats an HRESULT as hexadecimal text plus the system error message when available.
 * 将 HRESULT 格式化为十六进制文本，并在可用时附加系统错误消息。
 */
std::wstring HResultText(HRESULT hr) {
    wchar_t* buffer = nullptr;
    const DWORD flags = FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM | FORMAT_MESSAGE_IGNORE_INSERTS;
    const DWORD len = FormatMessageW(flags, nullptr, static_cast<DWORD>(hr), 0, reinterpret_cast<LPWSTR>(&buffer), 0, nullptr);

    std::wstringstream ss;
    ss << L"0x" << std::hex << std::uppercase << static_cast<unsigned long>(hr);
    if (len != 0 && buffer != nullptr) {
        std::wstring msg(buffer, len);
        while (!msg.empty() && (msg.back() == L'\r' || msg.back() == L'\n' || std::iswspace(msg.back()))) {
            msg.pop_back();
        }
        ss << L" (" << msg << L")";
        LocalFree(buffer);
    }
    return ss.str();
}

/**
 * Returns the current local timestamp with millisecond precision for log lines.
 * 返回带毫秒精度的当前本地时间戳，用于日志输出。
 */
std::wstring NowText() {
    const auto now = std::chrono::system_clock::now();
    const auto t = std::chrono::system_clock::to_time_t(now);
    const auto ms = std::chrono::duration_cast<std::chrono::milliseconds>(now.time_since_epoch()) % 1000;

    std::tm local{};
    localtime_s(&local, &t);

    std::wstringstream ss;
    ss << std::put_time(&local, L"%Y-%m-%d %H:%M:%S")
       << L"." << std::setfill(L'0') << std::setw(3) << ms.count();
    return ss.str();
}

/**
 * Writes a timestamped wide-character log message to standard output.
 * 将带时间戳的宽字符日志消息写入标准输出。
 */
void Log(const std::wstring& message) {
    std::wcout << L"[" << NowText() << L"] " << message << std::endl;
}

/**
 * Reads the Windows account name for the current monitor process.
 * 读取当前监控进程所属的 Windows 账户名。
 */
std::wstring CurrentUserName() {
    wchar_t buffer[512]{};
    DWORD size = static_cast<DWORD>(std::size(buffer));
    if (!GetUserNameW(buffer, &size)) {
        return L"<GetUserName failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())) + L">";
    }
    return buffer;
}

/**
 * Returns the current process identifier as display-ready text.
 * 以可直接显示的文本形式返回当前进程 ID。
 */
std::wstring CurrentProcessIdText() {
    return std::to_wstring(GetCurrentProcessId());
}

/**
 * Returns the Windows session identifier for the current process.
 * 返回当前进程所在的 Windows 会话 ID。
 */
std::wstring CurrentSessionIdText() {
    DWORD sessionId = 0;
    if (!ProcessIdToSessionId(GetCurrentProcessId(), &sessionId)) {
        return L"<ProcessIdToSessionId failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())) + L">";
    }
    return std::to_wstring(sessionId);
}

/**
 * Reports whether the current process token is elevated.
 * 报告当前进程令牌是否处于管理员提升状态。
 */
std::wstring CurrentElevationText() {
    HANDLE token = nullptr;
    if (!OpenProcessToken(GetCurrentProcess(), TOKEN_QUERY, &token)) {
        return L"<OpenProcessToken failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())) + L">";
    }

    TOKEN_ELEVATION elevation{};
    DWORD bytes = 0;
    const BOOL ok = GetTokenInformation(token, TokenElevation, &elevation, sizeof(elevation), &bytes);
    CloseHandle(token);
    if (!ok) {
        return L"<GetTokenInformation failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())) + L">";
    }

    return elevation.TokenIsElevated ? L"elevated" : L"not elevated";
}

/**
 * Reports whether another process token is elevated, identified by process ID.
 * 根据进程 ID 报告另一个进程令牌是否处于管理员提升状态。
 */
std::wstring ProcessElevationText(DWORD processId) {
    HANDLE process = OpenProcess(PROCESS_QUERY_LIMITED_INFORMATION, FALSE, processId);
    if (process == nullptr) {
        return L"<OpenProcess failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())) + L">";
    }

    HANDLE token = nullptr;
    if (!OpenProcessToken(process, TOKEN_QUERY, &token)) {
        const DWORD error = GetLastError();
        CloseHandle(process);
        return L"<OpenProcessToken failed: " + HResultText(HRESULT_FROM_WIN32(error)) + L">";
    }

    TOKEN_ELEVATION elevation{};
    DWORD bytes = 0;
    const BOOL ok = GetTokenInformation(token, TokenElevation, &elevation, sizeof(elevation), &bytes);
    const DWORD error = GetLastError();
    CloseHandle(token);
    CloseHandle(process);

    if (!ok) {
        return L"<GetTokenInformation failed: " + HResultText(HRESULT_FROM_WIN32(error)) + L">";
    }

    return elevation.TokenIsElevated ? L"elevated" : L"not elevated";
}

/**
 * Logs the monitor process identity, session, and elevation context.
 * 记录监控进程的身份、会话和权限提升上下文。
 */
void LogProcessContext() {
    Log(L"Monitor context: pid=" + CurrentProcessIdText()
        + L" user=\"" + CurrentUserName() + L"\""
        + L" session=" + CurrentSessionIdText()
        + L" elevation=" + CurrentElevationText());
}

/**
 * Lists visible devenv.exe processes and logs their session/elevation context.
 * 枚举当前进程可见的 devenv.exe，并记录其会话与权限提升状态。
 */
void LogVisibleDevenvProcesses() {
    HANDLE snapshot = CreateToolhelp32Snapshot(TH32CS_SNAPPROCESS, 0);
    if (snapshot == INVALID_HANDLE_VALUE) {
        Log(L"CreateToolhelp32Snapshot failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())));
        return;
    }

    PROCESSENTRY32W entry{};
    entry.dwSize = sizeof(entry);
    if (!Process32FirstW(snapshot, &entry)) {
        Log(L"Process32FirstW failed: " + HResultText(HRESULT_FROM_WIN32(GetLastError())));
        CloseHandle(snapshot);
        return;
    }

    std::size_t count = 0;
    do {
        if (_wcsicmp(entry.szExeFile, L"devenv.exe") != 0) {
            continue;
        }

        ++count;
        DWORD sessionId = 0;
        std::wstring sessionText = L"<unknown>";
        if (ProcessIdToSessionId(entry.th32ProcessID, &sessionId)) {
            sessionText = std::to_wstring(sessionId);
        }

        Log(L"Visible devenv.exe: pid=" + std::to_wstring(entry.th32ProcessID)
            + L" session=" + sessionText
            + L" elevation=" + ProcessElevationText(entry.th32ProcessID));
    } while (Process32NextW(snapshot, &entry));

    CloseHandle(snapshot);

    if (count == 0) {
        Log(L"No devenv.exe process is visible from this monitor process.");
    }
}

/**
 * Converts a COM VARIANT value into a printable wide string when possible.
 * 尽可能将 COM VARIANT 值转换为可打印的宽字符串。
 */
std::wstring VariantToString(const VARIANT& value) {
    VARIANT copy{};
    VariantInit(&copy);
    if (FAILED(VariantCopy(&copy, const_cast<VARIANT*>(&value)))) {
        return L"<variant-copy-failed>";
    }

    if (copy.vt == VT_BOOL) {
        const bool b = copy.boolVal == VARIANT_TRUE;
        VariantClear(&copy);
        return b ? L"true" : L"false";
    }

    VARIANT asString{};
    VariantInit(&asString);
    const HRESULT hr = VariantChangeType(&asString, &copy, 0, VT_BSTR);
    VariantClear(&copy);

    if (FAILED(hr) || asString.vt != VT_BSTR || asString.bstrVal == nullptr) {
        VariantClear(&asString);
        return L"<unprintable>";
    }

    std::wstring result(asString.bstrVal);
    VariantClear(&asString);
    return result;
}

/**
 * Builds a diagnostic name for a VARIANT type, including common modifier flags.
 * 为 VARIANT 类型生成诊断名称，并包含常见修饰标志。
 */
std::wstring VartypeText(VARTYPE vt) {
    std::wstringstream ss;
    ss << L"0x" << std::hex << std::uppercase << vt;

    const VARTYPE base = vt & VT_TYPEMASK;
    std::wstring name;
    switch (base) {
    case VT_EMPTY:
        name = L"VT_EMPTY";
        break;
    case VT_NULL:
        name = L"VT_NULL";
        break;
    case VT_I4:
        name = L"VT_I4";
        break;
    case VT_BOOL:
        name = L"VT_BOOL";
        break;
    case VT_BSTR:
        name = L"VT_BSTR";
        break;
    case VT_DISPATCH:
        name = L"VT_DISPATCH";
        break;
    case VT_UNKNOWN:
        name = L"VT_UNKNOWN";
        break;
    default:
        name = L"VT_" + std::to_wstring(base);
        break;
    }

    if ((vt & VT_BYREF) != 0) {
        name += L"|VT_BYREF";
    }
    if ((vt & VT_ARRAY) != 0) {
        name += L"|VT_ARRAY";
    }
    ss << L" (" << name << L")";
    return ss.str();
}

/**
 * Converts the EnvDTE build scope enum value into a readable label.
 * 将 EnvDTE 构建范围枚举值转换为可读标签。
 */
std::wstring BuildScopeName(const VARIANT& value) {
    if (value.vt != VT_I4 && value.vt != VT_INT && value.vt != VT_UI4) {
        return VariantToString(value);
    }

    const long v = value.lVal;
    switch (v) {
    case 1:
        return L"Solution(1)";
    case 2:
        return L"Batch(2)";
    case 3:
        return L"Project(3)";
    default:
        return L"Unknown(" + std::to_wstring(v) + L")";
    }
}

/**
 * Converts the EnvDTE build action enum value into a readable label.
 * 将 EnvDTE 构建动作枚举值转换为可读标签。
 */
std::wstring BuildActionName(const VARIANT& value) {
    if (value.vt != VT_I4 && value.vt != VT_INT && value.vt != VT_UI4) {
        return VariantToString(value);
    }

    const long v = value.lVal;
    switch (v) {
    case 1:
        return L"Build(1)";
    case 2:
        return L"RebuildAll(2)";
    case 3:
        return L"Clean(3)";
    case 4:
        return L"Deploy(4)";
    default:
        return L"Unknown(" + std::to_wstring(v) + L")";
    }
}

/**
 * Resolves a late-bound COM member name to its DISPID.
 * 将后期绑定 COM 成员名称解析为对应的 DISPID。
 */
HRESULT GetDispId(IDispatch* dispatch, const wchar_t* name, DISPID* dispid) {
    LPOLESTR names[] = {const_cast<LPOLESTR>(name)};
    return dispatch->GetIDsOfNames(IID_NULL, names, 1, LOCALE_USER_DEFAULT, dispid);
}

/**
 * Invokes a parameterless COM member with the requested dispatch flags.
 * 使用指定的调度标志调用无参数 COM 成员。
 */
HRESULT InvokeMember(IDispatch* dispatch, const wchar_t* name, WORD flags, VARIANT* result) {
    VariantInit(result);
    DISPID dispid = 0;
    HRESULT hr = GetDispId(dispatch, name, &dispid);
    if (FAILED(hr)) {
        return hr;
    }

    DISPPARAMS params{};
    return dispatch->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, flags, &params, result, nullptr, nullptr);
}

/**
 * Reads a parameterless COM property through IDispatch::Invoke.
 * 通过 IDispatch::Invoke 读取无参数 COM 属性。
 */
HRESULT InvokePropertyGet(IDispatch* dispatch, const wchar_t* name, VARIANT* result) {
    return InvokeMember(dispatch, name, DISPATCH_PROPERTYGET, result);
}

/**
 * Reads a COM property and converts the result to a string if the call succeeds.
 * 读取 COM 属性，并在调用成功时将结果转换为字符串。
 */
std::optional<std::wstring> GetStringProperty(IDispatch* dispatch, const wchar_t* name) {
    VARIANT result{};
    const HRESULT hr = InvokePropertyGet(dispatch, name, &result);
    if (FAILED(hr)) {
        return std::nullopt;
    }

    std::wstring text = VariantToString(result);
    VariantClear(&result);
    return text;
}

/**
 * Reads a COM property and returns the raw VARIANT for caller-owned cleanup.
 * 读取 COM 属性并返回原始 VARIANT，由调用方负责清理。
 */
std::optional<VARIANT> GetVariantProperty(IDispatch* dispatch, const wchar_t* name) {
    VARIANT result{};
    const HRESULT hr = InvokePropertyGet(dispatch, name, &result);
    if (FAILED(hr)) {
        return std::nullopt;
    }
    return result;
}

/**
 * Extracts an IDispatch pointer from common direct, by-reference, or nested VARIANT forms.
 * 从常见的直接、引用或嵌套 VARIANT 形式中提取 IDispatch 指针。
 */
IDispatch* DispatchFromVariant(const VARIANT& result) {
    if (result.vt == VT_DISPATCH && result.pdispVal != nullptr) {
        result.pdispVal->AddRef();
        return result.pdispVal;
    }

    if (result.vt == VT_UNKNOWN && result.punkVal != nullptr) {
        IDispatch* child = nullptr;
        result.punkVal->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(&child));
        return child;
    }

    if (result.vt == (VT_DISPATCH | VT_BYREF) && result.ppdispVal != nullptr && *result.ppdispVal != nullptr) {
        (*result.ppdispVal)->AddRef();
        return *result.ppdispVal;
    }

    if (result.vt == (VT_UNKNOWN | VT_BYREF) && result.ppunkVal != nullptr && *result.ppunkVal != nullptr) {
        IDispatch* child = nullptr;
        (*result.ppunkVal)->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(&child));
        return child;
    }

    if (result.vt == (VT_VARIANT | VT_BYREF) && result.pvarVal != nullptr) {
        return DispatchFromVariant(*result.pvarVal);
    }

    return nullptr;
}

/**
 * Extracts an IUnknown pointer from common direct, by-reference, or nested VARIANT forms.
 * 从常见的直接、引用或嵌套 VARIANT 形式中提取 IUnknown 指针。
 */
IUnknown* UnknownFromVariant(const VARIANT& result) {
    if (result.vt == VT_UNKNOWN && result.punkVal != nullptr) {
        result.punkVal->AddRef();
        return result.punkVal;
    }

    if (result.vt == VT_DISPATCH && result.pdispVal != nullptr) {
        result.pdispVal->AddRef();
        return result.pdispVal;
    }

    if (result.vt == (VT_UNKNOWN | VT_BYREF) && result.ppunkVal != nullptr && *result.ppunkVal != nullptr) {
        (*result.ppunkVal)->AddRef();
        return *result.ppunkVal;
    }

    if (result.vt == (VT_DISPATCH | VT_BYREF) && result.ppdispVal != nullptr && *result.ppdispVal != nullptr) {
        (*result.ppdispVal)->AddRef();
        return *result.ppdispVal;
    }

    if (result.vt == (VT_VARIANT | VT_BYREF) && result.pvarVal != nullptr) {
        return UnknownFromVariant(*result.pvarVal);
    }

    return nullptr;
}

/**
 * Reads a COM property and wraps the returned IDispatch pointer in ComPtr.
 * 读取 COM 属性，并将返回的 IDispatch 指针封装为 ComPtr。
 */
ComPtr<IDispatch> GetDispatchProperty(IDispatch* dispatch, const wchar_t* name) {
    VARIANT result{};
    const HRESULT hr = InvokePropertyGet(dispatch, name, &result);
    if (FAILED(hr)) {
        return {};
    }

    IDispatch* child = DispatchFromVariant(result);
    VariantClear(&result);
    return ComPtr<IDispatch>(child);
}

/**
 * Converts the EnvDTE build state enum value into a readable label.
 * 将 EnvDTE 构建状态枚举值转换为可读标签。
 */
std::wstring BuildStateName(const VARIANT& value) {
    if (value.vt != VT_I4 && value.vt != VT_INT && value.vt != VT_UI4) {
        return VariantToString(value);
    }

    const long v = value.lVal;
    switch (v) {
    case 1:
        return L"NotStarted(1)";
    case 2:
        return L"InProgress(2)";
    case 3:
        return L"Done(3)";
    default:
        return L"Unknown(" + std::to_wstring(v) + L")";
    }
}

/**
 * Formats a VARIANT value together with its VARIANT type for diagnostics.
 * 将 VARIANT 值及其类型一起格式化为诊断文本。
 */
std::wstring VariantDebugText(const VARIANT& value) {
    return VariantToString(value) + L" type=" + VartypeText(value.vt);
}

/**
 * Reads a best-effort snapshot of the active Visual Studio build state.
 * 尽最大可能读取当前 Visual Studio 构建状态快照。
 */
std::wstring ReadBuildSnapshot(IDispatch* dte) {
    if (dte == nullptr) {
        return L"snapshot=<no dte>";
    }

    ComPtr<IDispatch> solution = GetDispatchProperty(dte, L"Solution");
    if (!solution) {
        return L"snapshot=<no solution>";
    }

    ComPtr<IDispatch> solutionBuild = GetDispatchProperty(solution.get(), L"SolutionBuild");
    if (!solutionBuild) {
        return L"snapshot=<no solution build>";
    }

    std::wstring state = L"<missing>";
    if (auto stateValue = GetVariantProperty(solutionBuild.get(), L"BuildState")) {
        state = BuildStateName(*stateValue);
        VariantClear(&*stateValue);
    }

    std::wstring lastBuildInfo = L"<missing>";
    if (auto lastValue = GetVariantProperty(solutionBuild.get(), L"LastBuildInfo")) {
        lastBuildInfo = VariantToString(*lastValue);
        VariantClear(&*lastValue);
    }

    std::wstring configName = L"<missing>";
    std::wstring platformName = L"<missing>";
    ComPtr<IDispatch> activeConfig = GetDispatchProperty(solutionBuild.get(), L"ActiveConfiguration");
    if (activeConfig) {
        if (auto name = GetStringProperty(activeConfig.get(), L"Name")) {
            configName = *name;
        }
        if (auto platform = GetStringProperty(activeConfig.get(), L"PlatformName")) {
            platformName = *platform;
        }
    }

    return L"buildState=" + state
        + L" lastBuildInfo=" + lastBuildInfo
        + L" activeConfig=\"" + configName + L"\""
        + L" activePlatform=\"" + platformName + L"\"";
}

/**
 * Reads a COM member as IDispatch while logging each binding and invocation attempt.
 * 读取 COM 成员为 IDispatch，并记录每次绑定与调用尝试。
 */
ComPtr<IDispatch> GetDispatchMemberVerbose(IDispatch* dispatch, const wchar_t* name, const std::wstring& context) {
    DISPID dispid = 0;
    HRESULT hr = GetDispId(dispatch, name, &dispid);
    if (FAILED(hr)) {
        Log(context + L": GetIDsOfNames(\"" + name + L"\") failed: " + HResultText(hr));
        return {};
    }

    const WORD attempts[] = {
        DISPATCH_PROPERTYGET,
        DISPATCH_METHOD,
        static_cast<WORD>(DISPATCH_PROPERTYGET | DISPATCH_METHOD),
    };

    for (WORD flags : attempts) {
        VARIANT result{};
        VariantInit(&result);

        DISPPARAMS params{};
        hr = dispatch->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, flags, &params, &result, nullptr, nullptr);
        if (FAILED(hr)) {
            Log(context + L": Invoke(\"" + name + L"\", flags=" + std::to_wstring(flags) + L") failed: " + HResultText(hr));
            VariantClear(&result);
            continue;
        }

        Log(context + L": Invoke(\"" + name + L"\", flags=" + std::to_wstring(flags) + L") returned " + VartypeText(result.vt));
        IDispatch* child = DispatchFromVariant(result);
        VariantClear(&result);
        if (child != nullptr) {
            return ComPtr<IDispatch>(child);
        }
    }

    Log(context + L": \"" + name + L"\" did not return IDispatch.");
    return {};
}

/**
 * Reads a COM member as IUnknown while logging each binding and invocation attempt.
 * 读取 COM 成员为 IUnknown，并记录每次绑定与调用尝试。
 */
ComPtr<IUnknown> GetUnknownMemberVerbose(IDispatch* dispatch, const wchar_t* name, const std::wstring& context) {
    DISPID dispid = 0;
    HRESULT hr = GetDispId(dispatch, name, &dispid);
    if (FAILED(hr)) {
        Log(context + L": GetIDsOfNames(\"" + name + L"\") failed: " + HResultText(hr));
        return {};
    }

    const WORD attempts[] = {
        DISPATCH_PROPERTYGET,
        DISPATCH_METHOD,
        static_cast<WORD>(DISPATCH_PROPERTYGET | DISPATCH_METHOD),
    };

    for (WORD flags : attempts) {
        VARIANT result{};
        VariantInit(&result);

        DISPPARAMS params{};
        hr = dispatch->Invoke(dispid, IID_NULL, LOCALE_USER_DEFAULT, flags, &params, &result, nullptr, nullptr);
        if (FAILED(hr)) {
            Log(context + L": Invoke(\"" + name + L"\", flags=" + std::to_wstring(flags) + L") failed: " + HResultText(hr));
            VariantClear(&result);
            continue;
        }

        Log(context + L": Invoke(\"" + name + L"\", flags=" + std::to_wstring(flags) + L") returned " + VartypeText(result.vt));
        IUnknown* child = UnknownFromVariant(result);
        VariantClear(&result);
        if (child != nullptr) {
            return ComPtr<IUnknown>(child);
        }
    }

    Log(context + L": \"" + name + L"\" did not return IUnknown.");
    return {};
}

/**
 * Converts a GUID to its canonical brace-delimited string form.
 * 将 GUID 转换为带花括号的标准字符串形式。
 */
std::wstring GuidToString(REFGUID guid) {
    wchar_t buffer[64]{};
    StringFromGUID2(guid, buffer, static_cast<int>(std::size(buffer)));
    return buffer;
}

/**
 * Performs a case-insensitive substring check for wide strings.
 * 对宽字符串执行不区分大小写的子串检查。
 */
bool ContainsCaseInsensitive(std::wstring text, std::wstring needle) {
    std::transform(text.begin(), text.end(), text.begin(), [](wchar_t c) { return static_cast<wchar_t>(std::towlower(c)); });
    std::transform(needle.begin(), needle.end(), needle.begin(), [](wchar_t c) { return static_cast<wchar_t>(std::towlower(c)); });
    return text.find(needle) != std::wstring::npos;
}

struct DteInstanceInfo {
    std::wstring monikerName;
    ComPtr<IDispatch> dte;
};

struct RotScanResult {
    std::vector<DteInstanceInfo> dteInstances;
    std::size_t totalMonikers = 0;
    std::size_t displayNameFailures = 0;
    std::vector<std::wstring> displayNames;
};

/**
 * Scans the COM Running Object Table for Visual Studio DTE instances.
 * 扫描 COM 运行对象表，查找 Visual Studio DTE 实例。
 */
RotScanResult ScanRot(bool collectAllDisplayNames) {
    RotScanResult result;

    ComPtr<IRunningObjectTable> rot;
    HRESULT hr = GetRunningObjectTable(0, rot.put());
    if (FAILED(hr)) {
        Log(L"GetRunningObjectTable failed: " + HResultText(hr));
        return result;
    }

    ComPtr<IEnumMoniker> enumMoniker;
    hr = rot->EnumRunning(enumMoniker.put());
    if (FAILED(hr)) {
        Log(L"IRunningObjectTable::EnumRunning failed: " + HResultText(hr));
        return result;
    }

    ComPtr<IBindCtx> bindCtx;
    hr = CreateBindCtx(0, bindCtx.put());
    if (FAILED(hr)) {
        Log(L"CreateBindCtx failed: " + HResultText(hr));
        return result;
    }

    for (;;) {
        IMoniker* rawMoniker = nullptr;
        ULONG fetched = 0;
        hr = enumMoniker->Next(1, &rawMoniker, &fetched);
        if (hr != S_OK || fetched == 0) {
            break;
        }

        ++result.totalMonikers;
        ComPtr<IMoniker> moniker(rawMoniker);
        LPOLESTR displayNameRaw = nullptr;
        if (FAILED(moniker->GetDisplayName(bindCtx.get(), nullptr, &displayNameRaw)) || displayNameRaw == nullptr) {
            ++result.displayNameFailures;
            continue;
        }

        std::wstring displayName(displayNameRaw);
        CoTaskMemFree(displayNameRaw);

        if (collectAllDisplayNames) {
            result.displayNames.push_back(displayName);
        }

        if (!ContainsCaseInsensitive(displayName, L"VisualStudio.DTE")) {
            continue;
        }

        ComPtr<IUnknown> unknown;
        hr = rot->GetObject(moniker.get(), unknown.put());
        if (FAILED(hr)) {
            Log(L"ROT GetObject failed for " + displayName + L": " + HResultText(hr));
            continue;
        }

        IDispatch* rawDte = nullptr;
        hr = unknown->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(&rawDte));
        if (FAILED(hr) || rawDte == nullptr) {
            Log(L"ROT object is not IDispatch for " + displayName + L": " + HResultText(hr));
            continue;
        }

        result.dteInstances.push_back(DteInstanceInfo{displayName, ComPtr<IDispatch>(rawDte)});
    }

    return result;
}

/**
 * Enumerates Visual Studio DTE instances and optionally returns ROT scan counters.
 * 枚举 Visual Studio DTE 实例，并可选返回 ROT 扫描计数。
 */
std::vector<DteInstanceInfo> EnumerateDteInstances(std::size_t* totalMonikers, std::size_t* displayNameFailures) {
    auto scan = ScanRot(false);
    if (totalMonikers != nullptr) {
        *totalMonikers = scan.totalMonikers;
    }
    if (displayNameFailures != nullptr) {
        *displayNameFailures = scan.displayNameFailures;
    }
    return std::move(scan.dteInstances);
}

/**
 * Enumerates Visual Studio DTE instances without exposing scan counters.
 * 枚举 Visual Studio DTE 实例，不返回扫描计数。
 */
std::vector<DteInstanceInfo> EnumerateDteInstances() {
    return EnumerateDteInstances(nullptr, nullptr);
}

/**
 * Resolves DISPIDs for known BuildEvents methods from the event source type information.
 * 从事件源类型信息中解析已知 BuildEvents 方法的 DISPIDs。
 */
std::map<std::wstring, DISPID> GetEventDispIds(IUnknown* eventSource, REFIID eventIid) {
    std::map<std::wstring, DISPID> ids;

    ComPtr<IProvideClassInfo> classInfoProvider;
    if (FAILED(eventSource->QueryInterface(IID_IProvideClassInfo, reinterpret_cast<void**>(classInfoProvider.put())))) {
        return ids;
    }

    ComPtr<ITypeInfo> classInfo;
    if (FAILED(classInfoProvider->GetClassInfo(classInfo.put()))) {
        return ids;
    }

    TYPEATTR* classAttr = nullptr;
    if (FAILED(classInfo->GetTypeAttr(&classAttr)) || classAttr == nullptr) {
        return ids;
    }

    const UINT implTypeCount = classAttr->cImplTypes;
    classInfo->ReleaseTypeAttr(classAttr);

    for (UINT i = 0; i < implTypeCount; ++i) {
        HREFTYPE href = 0;
        if (FAILED(classInfo->GetRefTypeOfImplType(i, &href))) {
            continue;
        }

        ComPtr<ITypeInfo> implTypeInfo;
        if (FAILED(classInfo->GetRefTypeInfo(href, implTypeInfo.put()))) {
            continue;
        }

        TYPEATTR* implAttr = nullptr;
        if (FAILED(implTypeInfo->GetTypeAttr(&implAttr)) || implAttr == nullptr) {
            continue;
        }

        const bool guidMatches = IsEqualGUID(implAttr->guid, eventIid);
        implTypeInfo->ReleaseTypeAttr(implAttr);
        if (!guidMatches) {
            continue;
        }

        const wchar_t* names[] = {
            L"OnBuildBegin",
            L"OnBuildDone",
            L"OnBuildProjConfigBegin",
            L"OnBuildProjConfigDone",
        };

        for (const wchar_t* name : names) {
            LPOLESTR mutableName = const_cast<LPOLESTR>(name);
            DISPID dispid = 0;
            if (SUCCEEDED(implTypeInfo->GetIDsOfNames(&mutableName, 1, &dispid))) {
                ids.emplace(name, dispid);
            }
        }
        return ids;
    }

    return ids;
}

class BuildEventSink final : public IDispatch {
public:
    /**
     * Creates an event sink for one Visual Studio instance and prepares DISPID name lookup.
     * 为一个 Visual Studio 实例创建事件接收器，并准备 DISPID 名称映射。
     */
    BuildEventSink(
        std::wstring instanceName,
        std::wstring solutionName,
        ComPtr<IDispatch> dte,
        IID eventIid,
        std::map<std::wstring, DISPID> ids)
        : instanceName_(std::move(instanceName)),
          solutionName_(std::move(solutionName)),
          dte_(std::move(dte)),
          eventIid_(eventIid) {
        for (const auto& [name, id] : ids) {
            namesById_[id] = name;
        }

        // VS 2026 dte80a.olb _dispBuildEvents DISPIDs:
        // 3=OnBuildBegin, 4=OnBuildDone, 5=OnBuildProjConfigBegin,
        // 6=OnBuildProjConfigDone. Keep these as a fallback when the event
        // object does not expose type info through IProvideClassInfo.
        //
        // VS 2026 can also raise DISPID 1 with three Boolean arguments through
        // this connection point. It is not listed in dte80a.olb as part of
        // _dispBuildEvents, so keep it explicitly labeled as undocumented.
        namesById_.try_emplace(1, L"OnBuildStatusUndocumented");
        namesById_.try_emplace(3, L"OnBuildBegin");
        namesById_.try_emplace(4, L"OnBuildDone");
        namesById_.try_emplace(5, L"OnBuildProjConfigBegin");
        namesById_.try_emplace(6, L"OnBuildProjConfigDone");
    }

    /**
     * Increments the COM reference count for this event sink.
     * 增加此事件接收器的 COM 引用计数。
     */
    ULONG STDMETHODCALLTYPE AddRef() override {
        return ++refCount_;
    }

    /**
     * Decrements the COM reference count and deletes this sink at zero.
     * 减少 COM 引用计数，并在计数为零时删除此接收器。
     */
    ULONG STDMETHODCALLTYPE Release() override {
        const ULONG count = --refCount_;
        if (count == 0) {
            delete this;
        }
        return count;
    }

    /**
     * Exposes IUnknown, IDispatch, and the active build event interface.
     * 暴露 IUnknown、IDispatch 以及当前构建事件接口。
     */
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** object) override {
        if (object == nullptr) {
            return E_POINTER;
        }

        if (IsEqualGUID(riid, IID_IUnknown)
            || IsEqualGUID(riid, IID_IDispatch)
            || IsEqualGUID(riid, eventIid_)) {
            *object = static_cast<IDispatch*>(this);
            AddRef();
            return S_OK;
        }

        *object = nullptr;
        return E_NOINTERFACE;
    }

    /**
     * Reports that this sink does not provide runtime type information.
     * 报告此接收器不提供运行时类型信息。
     */
    HRESULT STDMETHODCALLTYPE GetTypeInfoCount(UINT* pctinfo) override {
        if (pctinfo != nullptr) {
            *pctinfo = 0;
        }
        return S_OK;
    }

    /**
     * Returns E_NOTIMPL because the sink relies on DISPID dispatch only.
     * 返回 E_NOTIMPL，因为此接收器仅依赖 DISPID 分发。
     */
    HRESULT STDMETHODCALLTYPE GetTypeInfo(UINT, LCID, ITypeInfo**) override {
        return E_NOTIMPL;
    }

    /**
     * Returns E_NOTIMPL because Visual Studio invokes the sink by DISPID.
     * 返回 E_NOTIMPL，因为 Visual Studio 通过 DISPID 调用此接收器。
     */
    HRESULT STDMETHODCALLTYPE GetIDsOfNames(REFIID, LPOLESTR*, UINT, LCID, DISPID*) override {
        return E_NOTIMPL;
    }

    /**
     * Dispatches incoming Visual Studio build events to typed logging handlers.
     * 将收到的 Visual Studio 构建事件分发到对应的日志处理函数。
     */
    HRESULT STDMETHODCALLTYPE Invoke(
        DISPID dispidMember,
        REFIID,
        LCID,
        WORD,
        DISPPARAMS* params,
        VARIANT*,
        EXCEPINFO*,
        UINT*) override {
        const auto it = namesById_.find(dispidMember);
        const std::wstring eventName = it == namesById_.end()
            ? L"UnknownBuildEvent(" + std::to_wstring(dispidMember) + L")"
            : it->second;

        if (eventName == L"OnBuildBegin") {
            OnBuildBegin(params);
        } else if (eventName == L"OnBuildDone") {
            OnBuildDone(params);
        } else if (eventName == L"OnBuildProjConfigBegin") {
            OnBuildProjConfigBegin(params);
        } else if (eventName == L"OnBuildProjConfigDone") {
            OnBuildProjConfigDone(params);
        } else if (eventName == L"OnBuildStatusUndocumented") {
            OnBuildStatusUndocumented(dispidMember, params);
        } else {
            Log(Prefix() + L" " + eventName + L" argc=" + std::to_wstring(params ? params->cArgs : 0)
                + L" args=[" + FormatArgs(params) + L"] "
                + Snapshot());
        }

        return S_OK;
    }

private:
    /**
     * Builds the log prefix that identifies the Visual Studio instance.
     * 构建用于标识 Visual Studio 实例的日志前缀。
     */
    std::wstring Prefix() const {
        return L"[VS " + instanceName_ + L"]";
    }

    /**
     * Reads the latest build-state snapshot for this sink's DTE object.
     * 读取此接收器关联 DTE 对象的最新构建状态快照。
     */
    std::wstring Snapshot() const {
        return ReadBuildSnapshot(dte_.get());
    }

    /**
     * Returns an event argument by normal left-to-right order despite COM reverse storage.
     * 按正常从左到右顺序返回事件参数，屏蔽 COM 反向存储细节。
     */
    std::wstring Arg(DISPPARAMS* params, UINT normalIndex) const {
        if (params == nullptr || normalIndex >= params->cArgs) {
            return L"<missing>";
        }
        const UINT reverseIndex = params->cArgs - 1 - normalIndex;
        return VariantToString(params->rgvarg[reverseIndex]);
    }

    /**
     * Returns an event argument with both value and VARIANT type diagnostics.
     * 返回包含参数值和 VARIANT 类型诊断信息的事件参数。
     */
    std::wstring ArgDebug(DISPPARAMS* params, UINT normalIndex) const {
        if (params == nullptr || normalIndex >= params->cArgs) {
            return L"<missing>";
        }
        const UINT reverseIndex = params->cArgs - 1 - normalIndex;
        return VariantDebugText(params->rgvarg[reverseIndex]);
    }

    /**
     * Returns a raw event argument pointer by normal argument index.
     * 按正常参数索引返回原始事件参数指针。
     */
    const VARIANT* RawArg(DISPPARAMS* params, UINT normalIndex) const {
        if (params == nullptr || normalIndex >= params->cArgs) {
            return nullptr;
        }
        const UINT reverseIndex = params->cArgs - 1 - normalIndex;
        return &params->rgvarg[reverseIndex];
    }

    /**
     * Formats all event arguments for diagnostic logging.
     * 将所有事件参数格式化为诊断日志文本。
     */
    std::wstring FormatArgs(DISPPARAMS* params) const {
        if (params == nullptr || params->cArgs == 0) {
            return L"";
        }

        std::wstring result;
        for (UINT i = 0; i < params->cArgs; ++i) {
            if (i != 0) {
                result += L", ";
            }
            result += L"#" + std::to_wstring(i) + L"=" + ArgDebug(params, i);
        }
        return result;
    }

    /**
     * Logs the start of a solution, batch, or project build operation.
     * 记录解决方案、批处理或项目构建操作的开始。
     */
    void OnBuildBegin(DISPPARAMS* params) {
        const VARIANT* scope = RawArg(params, 0);
        const VARIANT* action = RawArg(params, 1);

        Log(Prefix() + L" BUILD_BEGIN"
            + L" solution=\"" + solutionName_ + L"\""
            + L" scope=" + (scope ? BuildScopeName(*scope) : L"<missing>")
            + L" action=" + (action ? BuildActionName(*action) : L"<missing>")
            + L" argc=" + std::to_wstring(params ? params->cArgs : 0)
            + L" " + Snapshot());
    }

    /**
     * Logs the completion of a solution, batch, or project build operation.
     * 记录解决方案、批处理或项目构建操作的完成。
     */
    void OnBuildDone(DISPPARAMS* params) {
        const VARIANT* scope = RawArg(params, 0);
        const VARIANT* action = RawArg(params, 1);

        Log(Prefix() + L" BUILD_DONE"
            + L" solution=\"" + solutionName_ + L"\""
            + L" scope=" + (scope ? BuildScopeName(*scope) : L"<missing>")
            + L" action=" + (action ? BuildActionName(*action) : L"<missing>")
            + L" argc=" + std::to_wstring(params ? params->cArgs : 0)
            + L" " + Snapshot());
    }

    /**
     * Logs the start of a project configuration build step.
     * 记录项目配置构建步骤的开始。
     */
    void OnBuildProjConfigBegin(DISPPARAMS* params) {
        Log(Prefix() + L" PROJECT_CONFIG_BEGIN"
            + L" project=\"" + Arg(params, 0) + L"\""
            + L" projectConfig=\"" + Arg(params, 1) + L"\""
            + L" platform=\"" + Arg(params, 2) + L"\""
            + L" solutionConfig=\"" + Arg(params, 3) + L"\""
            + L" solution=\"" + solutionName_ + L"\""
            + L" " + Snapshot());
    }

    /**
     * Logs the completion and success flag of a project configuration build step.
     * 记录项目配置构建步骤的完成及成功标志。
     */
    void OnBuildProjConfigDone(DISPPARAMS* params) {
        Log(Prefix() + L" PROJECT_CONFIG_DONE"
            + L" project=\"" + Arg(params, 0) + L"\""
            + L" projectConfig=\"" + Arg(params, 1) + L"\""
            + L" platform=\"" + Arg(params, 2) + L"\""
            + L" solutionConfig=\"" + Arg(params, 3) + L"\""
            + L" success=" + Arg(params, 4)
            + L" solution=\"" + solutionName_ + L"\""
            + L" " + Snapshot());
    }

    /**
     * Logs a Visual Studio build-status event that is not declared in the type library.
     * 记录未在类型库中声明的 Visual Studio 构建状态事件。
     */
    void OnBuildStatusUndocumented(DISPID dispid, DISPPARAMS* params) {
        Log(Prefix() + L" BUILD_STATUS_UNDOCUMENTED"
            + L" dispid=" + std::to_wstring(dispid)
            + L" argc=" + std::to_wstring(params ? params->cArgs : 0)
            + L" args=[" + FormatArgs(params) + L"]"
            + L" note=\"not listed in EnvDTE _dispBuildEvents type library\""
            + L" solution=\"" + solutionName_ + L"\""
            + L" " + Snapshot());
    }

    std::atomic_ulong refCount_{1};
    std::wstring instanceName_;
    std::wstring solutionName_;
    ComPtr<IDispatch> dte_;
    IID eventIid_{};
    std::map<DISPID, std::wstring> namesById_;
};

struct AttachedInstance {
    std::wstring monikerName;
    std::wstring solutionName;
    ComPtr<IDispatch> dte;
    ComPtr<IUnknown> buildEvents;
    ComPtr<IConnectionPoint> connectionPoint;
    ComPtr<BuildEventSink> sink;
    DWORD cookie = 0;

    /**
     * Unsubscribes from the BuildEvents connection point before releasing COM objects.
     * 在释放 COM 对象前取消订阅 BuildEvents 连接点。
     */
    ~AttachedInstance() {
        if (connectionPoint && cookie != 0) {
            connectionPoint->Unadvise(cookie);
        }
    }
};

/**
 * Reads the full solution path from a DTE instance, or a clear placeholder if unavailable.
 * 从 DTE 实例读取完整解决方案路径；不可用时返回明确占位文本。
 */
std::wstring ReadSolutionName(IDispatch* dte) {
    ComPtr<IDispatch> solution = GetDispatchProperty(dte, L"Solution");
    if (!solution) {
        return L"<no solution object>";
    }

    auto fullName = GetStringProperty(solution.get(), L"FullName");
    if (fullName && !fullName->empty()) {
        return *fullName;
    }

    return L"<no solution loaded>";
}

/**
 * Checks whether a ROT moniker has already been attached to avoid duplicate subscriptions.
 * 检查某个 ROT 名称是否已附加，避免重复订阅。
 */
bool AlreadyAttached(const std::vector<std::unique_ptr<AttachedInstance>>& attached, const std::wstring& monikerName) {
    return std::any_of(attached.begin(), attached.end(), [&](const auto& item) {
        return item->monikerName == monikerName;
    });
}

/**
 * Connects to one DTE instance's BuildEvents connection point and returns the active attachment.
 * 连接到一个 DTE 实例的 BuildEvents 连接点，并返回有效的附加对象。
 */
std::unique_ptr<AttachedInstance> TryAttachBuildEvents(DteInstanceInfo&& info) {
    auto solutionName = ReadSolutionName(info.dte.get());

    ComPtr<IDispatch> events = GetDispatchMemberVerbose(info.dte.get(), L"Events", info.monikerName + L" DTE");
    if (!events) {
        Log(L"Failed to read DTE.Events for " + info.monikerName);
        return nullptr;
    }

    ComPtr<IUnknown> buildEvents = GetUnknownMemberVerbose(events.get(), L"BuildEvents", info.monikerName + L" DTE.Events");
    if (!buildEvents) {
        Log(L"Failed to read DTE.Events.BuildEvents for " + info.monikerName);
        return nullptr;
    }

    ComPtr<IConnectionPointContainer> container;
    HRESULT hr = buildEvents->QueryInterface(IID_IConnectionPointContainer, reinterpret_cast<void**>(container.put()));
    if (FAILED(hr)) {
        Log(L"BuildEvents does not expose IConnectionPointContainer for " + info.monikerName + L": " + HResultText(hr));
        return nullptr;
    }

    ComPtr<IConnectionPoint> connectionPoint;
    hr = container->FindConnectionPoint(DIID_DispBuildEvents, connectionPoint.put());
    if (FAILED(hr)) {
        Log(L"FindConnectionPoint(_dispBuildEvents) failed for " + info.monikerName + L": " + HResultText(hr));
        return nullptr;
    }

    IID eventIid{};
    hr = connectionPoint->GetConnectionInterface(&eventIid);
    if (FAILED(hr)) {
        Log(L"GetConnectionInterface failed for " + info.monikerName + L": " + HResultText(hr));
        return nullptr;
    }

    auto ids = GetEventDispIds(buildEvents.get(), eventIid);
    if (ids.empty()) {
        Log(L"Could not resolve BuildEvents DISPIDs from type info; using EnvDTE fallback DISPIDs 1..4.");
    }

    IDispatch* dteForSink = info.dte.get();
    dteForSink->AddRef();
    auto sink = ComPtr<BuildEventSink>(new BuildEventSink(
        info.monikerName,
        solutionName,
        ComPtr<IDispatch>(dteForSink),
        eventIid,
        std::move(ids)));

    DWORD cookie = 0;
    hr = connectionPoint->Advise(static_cast<IDispatch*>(sink.get()), &cookie);
    if (FAILED(hr)) {
        Log(L"Advise BuildEvents failed for " + info.monikerName + L": " + HResultText(hr));
        return nullptr;
    }

    auto instance = std::make_unique<AttachedInstance>();
    instance->monikerName = std::move(info.monikerName);
    instance->solutionName = std::move(solutionName);
    instance->dte = std::move(info.dte);
    instance->buildEvents = std::move(buildEvents);
    instance->connectionPoint = std::move(connectionPoint);
    instance->sink = std::move(sink);
    instance->cookie = cookie;

    Log(L"Attached BuildEvents: " + instance->monikerName
        + L" eventIid=" + GuidToString(eventIid)
        + L" solution=\"" + instance->solutionName + L"\"");
    return instance;
}

/**
 * Handles console close and Ctrl+C events by requesting a graceful shutdown.
 * 处理控制台关闭和 Ctrl+C 事件，请求程序优雅退出。
 */
BOOL WINAPI ConsoleHandler(DWORD controlType) {
    switch (controlType) {
    case CTRL_C_EVENT:
    case CTRL_BREAK_EVENT:
    case CTRL_CLOSE_EVENT:
        g_running = false;
        return TRUE;
    default:
        return FALSE;
    }
}

/**
 * Pumps the STA message queue for a bounded duration so COM events can be delivered.
 * 在限定时间内泵送 STA 消息队列，使 COM 事件能够被分发。
 */
void PumpMessagesFor(std::chrono::milliseconds duration) {
    const auto end = std::chrono::steady_clock::now() + duration;
    while (g_running && std::chrono::steady_clock::now() < end) {
        MSG msg{};
        while (PeekMessageW(&msg, nullptr, 0, 0, PM_REMOVE)) {
            TranslateMessage(&msg);
            DispatchMessageW(&msg);
        }
        std::this_thread::sleep_for(std::chrono::milliseconds(20));
    }
}

/**
 * Prints supported command-line options for this monitor executable.
 * 打印此监控程序支持的命令行选项。
 */
void PrintUsage() {
    std::wcout << L"Usage:" << std::endl;
    std::wcout << L"  vs_build_monitor.exe              Attach to VS DTE BuildEvents" << std::endl;
    std::wcout << L"  vs_build_monitor.exe --dump-rot   Print visible COM ROT display names and exit" << std::endl;
}

} // namespace

/**
 * Entry point that initializes COM, attaches to visible Visual Studio instances, and logs build events.
 * 程序入口：初始化 COM，附加到可见的 Visual Studio 实例，并记录构建事件。
 */
int wmain(int argc, wchar_t* argv[]) {
    SetConsoleOutputCP(CP_UTF8);
    std::wcout << L"vs_build_monitor - DTE BuildEvents monitor" << std::endl;

    bool dumpRot = false;
    for (int i = 1; i < argc; ++i) {
        const std::wstring arg = argv[i];
        if (arg == L"--dump-rot") {
            dumpRot = true;
        } else if (arg == L"--help" || arg == L"-h" || arg == L"/?") {
            PrintUsage();
            return 0;
        } else {
            std::wcerr << L"Unknown argument: " << arg << std::endl;
            PrintUsage();
            return 2;
        }
    }

    SetConsoleCtrlHandler(ConsoleHandler, TRUE);

    const HRESULT initHr = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(initHr)) {
        Log(L"CoInitializeEx failed: " + HResultText(initHr));
        return 1;
    }

    LogProcessContext();
    LogVisibleDevenvProcesses();

    if (dumpRot) {
        auto scan = ScanRot(true);
        Log(L"ROT visible monikers=" + std::to_wstring(scan.totalMonikers)
            + L" displayNameFailures=" + std::to_wstring(scan.displayNameFailures)
            + L" dteMatches=" + std::to_wstring(scan.dteInstances.size()));

        for (const auto& name : scan.displayNames) {
            std::wcout << L"ROT: " << name << std::endl;
        }

        CoUninitialize();
        return scan.dteInstances.empty() ? 3 : 0;
    }

    std::wcout << L"Press Ctrl+C to stop." << std::endl;

    std::vector<std::unique_ptr<AttachedInstance>> attached;
    auto lastScan = std::chrono::steady_clock::time_point{};

    while (g_running) {
        const auto now = std::chrono::steady_clock::now();
        if (now - lastScan >= std::chrono::seconds(2)) {
            lastScan = now;
            std::size_t totalMonikers = 0;
            std::size_t displayNameFailures = 0;
            auto instances = EnumerateDteInstances(&totalMonikers, &displayNameFailures);
            for (auto& instance : instances) {
                if (AlreadyAttached(attached, instance.monikerName)) {
                    continue;
                }

                auto attachedInstance = TryAttachBuildEvents(std::move(instance));
                if (attachedInstance) {
                    attached.push_back(std::move(attachedInstance));
                }
            }

            if (attached.empty()) {
                Log(L"No running Visual Studio DTE instance found yet."
                    L" ROT visible monikers=" + std::to_wstring(totalMonikers)
                    + L" displayNameFailures=" + std::to_wstring(displayNameFailures)
                    + L" dteMatches=" + std::to_wstring(instances.size()));
                Log(L"If Visual Studio is open, run this monitor from the same Windows user, same desktop session, and same elevation level as devenv.exe.");
            }
        }

        PumpMessagesFor(std::chrono::milliseconds(200));
    }

    Log(L"Stopping monitor.");
    attached.clear();
    CoUninitialize();
    return 0;
}
