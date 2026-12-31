#define UNICODE
#define COBJMACROS
#include <windows.h>
#include <shlwapi.h>
#include <shlobj.h>
#include <WebView2.h>

static HWND window;
static ICoreWebView2Controller *controller;
static const wchar_t title[] = L"Bloody Office Sheets";

static void failure(void) {
    MessageBoxW(window, L"Could not open Sheets. Keep Sheets.html next to the app and install Microsoft Edge WebView2 Runtime.", title, MB_ICONERROR);
    PostQuitMessage(1);
}

static void resize(void) {
    RECT bounds;
    GetClientRect(window, &bounds);
    if (controller) ICoreWebView2Controller_put_Bounds(controller, bounds);
}

// These two COM callbacks have static lifetime, including during async creation.
#define HANDLER(type, name, callback) \
    static HRESULT STDMETHODCALLTYPE name##Query(type *self, REFIID iid, void **out) { \
        if (!out) return E_POINTER; \
        *out = NULL; \
        if (!IsEqualIID(iid, &IID_IUnknown) && !IsEqualIID(iid, &IID_##type)) return E_NOINTERFACE; \
        *out = self; \
        return S_OK; \
    } \
    static ULONG STDMETHODCALLTYPE name##Ref(type *self) { return 1; } \
    static type##Vtbl name##Methods = {name##Query, name##Ref, name##Ref, callback}; \
    static type name = { &name##Methods }

static HRESULT STDMETHODCALLTYPE ready(ICoreWebView2CreateCoreWebView2ControllerCompletedHandler *self,
    HRESULT status, ICoreWebView2Controller *result) {
    if (FAILED(status) || !result) { failure(); return S_OK; }
    controller = result;
    ICoreWebView2Controller_AddRef(controller);
    resize();
    ICoreWebView2 *view = NULL;
    if (FAILED(ICoreWebView2Controller_get_CoreWebView2(controller, &view))) { failure(); return S_OK; }
    WCHAR path[MAX_PATH], url[2048];
    DWORD capacity = ARRAYSIZE(url);
    DWORD size = GetModuleFileNameW(NULL, path, MAX_PATH);
    if (!size || size >= MAX_PATH || !PathRemoveFileSpecW(path) ||
        !PathAppendW(path, L"Sheets.html") || !PathFileExistsW(path) ||
        FAILED(UrlCreateFromPathW(path, url, &capacity, 0)) ||
        FAILED(ICoreWebView2_Navigate(view, url))) failure();
    ICoreWebView2_Release(view);
    ICoreWebView2Controller_MoveFocus(controller, COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC);
    return S_OK;
}
HANDLER(ICoreWebView2CreateCoreWebView2ControllerCompletedHandler, onReady, ready);

static HRESULT STDMETHODCALLTYPE created(ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler *self,
    HRESULT status, ICoreWebView2Environment *env) {
    if (FAILED(status) || !env || FAILED(ICoreWebView2Environment_CreateCoreWebView2Controller(env, window, &onReady))) failure();
    return S_OK;
}
HANDLER(ICoreWebView2CreateCoreWebView2EnvironmentCompletedHandler, onCreated, created);

static LRESULT CALLBACK events(HWND hwnd, UINT msg, WPARAM w, LPARAM l) {
    switch (msg) {
    case WM_SIZE: resize(); return 0;
    case WM_SETFOCUS:
        if (controller) ICoreWebView2Controller_MoveFocus(controller, COREWEBVIEW2_MOVE_FOCUS_REASON_PROGRAMMATIC);
        return 0;
    case WM_DESTROY: PostQuitMessage(0); return 0;
    }
    return DefWindowProcW(hwnd, msg, w, l);
}

int WINAPI WinMain(HINSTANCE instance, HINSTANCE previous, LPSTR args, int show) {
    if (FAILED(CoInitializeEx(NULL, COINIT_APARTMENTTHREADED))) return 1;
    SetProcessDPIAware();
    WNDCLASSW wc = {.lpfnWndProc = events, .hInstance = instance, .lpszClassName = L"BloodyOfficeSheets",
        .hCursor = LoadCursor(NULL, IDC_ARROW)};
    if (!RegisterClassW(&wc)) return 1;
    window = CreateWindowW(wc.lpszClassName, title, WS_OVERLAPPEDWINDOW,
        CW_USEDEFAULT, CW_USEDEFAULT, 1200, 800, NULL, NULL, instance, NULL);
    if (!window) return 1;
    ShowWindow(window, show);
    WCHAR profile[MAX_PATH];
    if (FAILED(SHGetFolderPathW(NULL, CSIDL_LOCAL_APPDATA, NULL, 0, profile)) ||
        !PathAppendW(profile,L"BloodyOfficeSheets") ||
        FAILED(CreateCoreWebView2EnvironmentWithOptions(NULL,profile,NULL,&onCreated))) failure();
    MSG msg = {0};
    while (GetMessageW(&msg,NULL,0,0) > 0) {
        TranslateMessage(&msg);
        DispatchMessageW(&msg);
    }
    if (controller) {
        ICoreWebView2Controller_Close(controller);
        ICoreWebView2Controller_Release(controller);
    }
    CoUninitialize();
    return (int)msg.wParam;
}
