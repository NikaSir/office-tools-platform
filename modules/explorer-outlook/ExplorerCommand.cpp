// SPDX-License-Identifier: MIT
#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <shobjidl.h>
#include <shlwapi.h>
#include <wrl/client.h>
#include <atomic>
#include <string>
#include <new>
using Microsoft::WRL::ComPtr;

static const CLSID CLSID_Send = {0x3f79c866,0xb17f,0x4af5,{0x9d,0xc0,0x37,0x7d,0x12,0x48,0x72,0xd1}};
static HMODULE module;
static std::atomic<long> objects{0}, locks{0};
constexpr DWORD maxFiles = 100;

static HRESULT Fail(const wchar_t* message, HRESULT hr) noexcept {
    MessageBoxW(nullptr, message, L"Office Tools — Outlook", MB_OK | MB_ICONWARNING);
    return hr;
}

// Windows argv quoting, including trailing backslashes. Never invoke cmd.exe.
static std::wstring Quote(const std::wstring& value) {
    std::wstring result = L"\"";
    size_t slash = 0;
    for (wchar_t c : value) {
        if (c == L'\\') { ++slash; continue; }
        if (c == L'"') result.append(slash * 2 + 1, L'\\');
        else result.append(slash, L'\\');
        slash = 0;
        result += c;
    }
    result.append(slash * 2, L'\\');
    return result + L"\"";
}

struct Command final : IExplorerCommand {
    std::atomic<ULONG> refs{1};
    Command() { ++objects; }
    ~Command() { --objects; }
    IFACEMETHODIMP QueryInterface(REFIID iid, void** out) override {
        if (!out) return E_POINTER;
        *out = nullptr;
        if (iid != IID_IUnknown && iid != __uuidof(IExplorerCommand)) return E_NOINTERFACE;
        *out = static_cast<IExplorerCommand*>(this); AddRef(); return S_OK;
    }
    IFACEMETHODIMP_(ULONG) AddRef() override { return ++refs; }
    IFACEMETHODIMP_(ULONG) Release() override {
        ULONG remaining = --refs; if (!remaining) delete this; return remaining;
    }
    IFACEMETHODIMP GetTitle(IShellItemArray*, LPWSTR* title) override {
        return SHStrDupW(L"Отправить через Outlook", title);
    }
    IFACEMETHODIMP GetIcon(IShellItemArray*, LPWSTR* icon) override { *icon=nullptr; return E_NOTIMPL; }
    IFACEMETHODIMP GetToolTip(IShellItemArray*, LPWSTR* tip) override {
        return SHStrDupW(L"Создать письмо с выбранными файлами", tip);
    }
    IFACEMETHODIMP GetCanonicalName(GUID* guid) override { *guid=CLSID_Send; return S_OK; }
    IFACEMETHODIMP GetFlags(EXPCMDFLAGS* flags) override { *flags=ECF_DEFAULT; return S_OK; }
    IFACEMETHODIMP EnumSubCommands(IEnumExplorerCommand** result) override { *result=nullptr; return E_NOTIMPL; }
    IFACEMETHODIMP GetState(IShellItemArray* items, BOOL, EXPCMDSTATE* state) override {
        DWORD count=0;
        *state=ECS_HIDDEN;
        if (items && SUCCEEDED(items->GetCount(&count)) && count>0 && count<=maxFiles)
            *state=ECS_ENABLED;
        return S_OK; // No Outlook activation, file or network IO on menu construction.
    }
    IFACEMETHODIMP Invoke(IShellItemArray* items, IBindCtx*) override {
        try {
            DWORD count=0;
            if (!items || FAILED(items->GetCount(&count)) || count==0 || count>maxFiles)
                return Fail(L"Выберите от 1 до 100 файлов.", E_INVALIDARG);
            wchar_t path[32768];
            DWORD len=GetModuleFileNameW(module,path,32768);
            if (!len || len>=32768) return Fail(L"Не найден путь модуля Office Tools.", E_FAIL);
            std::wstring exe(path,len);
            size_t sep=exe.find_last_of(L'\\');
            if (sep==std::wstring::npos) return E_FAIL;
            exe=exe.substr(0,sep+1)+L"OfficeSendToOutlook.exe";
            std::wstring cmd=Quote(exe);
            for (DWORD i=0;i<count;++i) {
                ComPtr<IShellItem> item;
                PWSTR file=nullptr;
                HRESULT hr=items->GetItemAt(i,&item);
                if (FAILED(hr)) return Fail(L"Не удалось получить выбранный файл.",hr);
                hr=item->GetDisplayName(SIGDN_FILESYSPATH,&file);
                if (FAILED(hr) || !file) {
                    CoTaskMemFree(file);
                    return Fail(L"Поддерживаются только файлы файловой системы.", FAILED(hr)?hr:E_FAIL);
                }
                // Free COM allocation even if string construction throws.
                std::wstring arg;
                try { arg=Quote(file); } catch (...) { CoTaskMemFree(file); throw; }
                CoTaskMemFree(file);
                if(cmd.size()+arg.size()+1>=32767)
                    return Fail(L"Слишком длинный список файлов. Уменьшите число выбранных файлов.", E_INVALIDARG);
                cmd+=L" "; cmd+=arg;
            }
            STARTUPINFOW si{}; si.cb=sizeof(si); PROCESS_INFORMATION pi{};
            if (!CreateProcessW(exe.c_str(),cmd.data(),nullptr,nullptr,FALSE,0,nullptr,nullptr,&si,&pi))
                return Fail(L"Не удалось запустить компонент Outlook.",HRESULT_FROM_WIN32(GetLastError()));
            CloseHandle(pi.hThread); CloseHandle(pi.hProcess);
            return S_OK;
        } catch (const std::bad_alloc&) { return E_OUTOFMEMORY; }
          catch (...) { return E_FAIL; }
    }
};

struct Factory final : IClassFactory {
    std::atomic<ULONG> refs{1};
    Factory(){ ++objects; }
    ~Factory(){ --objects; }
    IFACEMETHODIMP QueryInterface(REFIID iid, void** out) override {
        if (!out) return E_POINTER; *out=nullptr;
        if (iid!=IID_IUnknown && iid!=IID_IClassFactory) return E_NOINTERFACE;
        *out=static_cast<IClassFactory*>(this); AddRef(); return S_OK;
    }
    IFACEMETHODIMP_(ULONG) AddRef() override { return ++refs; }
    IFACEMETHODIMP_(ULONG) Release() override {
        ULONG remaining=--refs; if(!remaining) delete this; return remaining;
    }
    IFACEMETHODIMP CreateInstance(IUnknown* outer, REFIID iid, void** out) override {
        if (!out) return E_POINTER; *out=nullptr;
        if (outer) return CLASS_E_NOAGGREGATION;
        auto command=new(std::nothrow) Command;
        if(!command) return E_OUTOFMEMORY;
        HRESULT hr=command->QueryInterface(iid,out); command->Release(); return hr;
    }
    IFACEMETHODIMP LockServer(BOOL lock) override { if(lock) ++locks; else --locks; return S_OK; }
};
extern "C" __declspec(dllexport) HRESULT WINAPI DllGetClassObject(REFCLSID clsid, REFIID iid, void** out) {
    if (!out) return E_POINTER; *out=nullptr;
    if (clsid!=CLSID_Send) return CLASS_E_CLASSNOTAVAILABLE;
    auto factory=new(std::nothrow) Factory;
    if(!factory) return E_OUTOFMEMORY;
    HRESULT hr=factory->QueryInterface(iid,out); factory->Release(); return hr;
}
extern "C" __declspec(dllexport) HRESULT WINAPI DllCanUnloadNow() {
    return objects==0 && locks==0 ? S_OK : S_FALSE;
}
BOOL WINAPI DllMain(HINSTANCE instance,DWORD reason,LPVOID) {
    if(reason==DLL_PROCESS_ATTACH) { module=instance; DisableThreadLibraryCalls(instance); }
    return TRUE;
}
