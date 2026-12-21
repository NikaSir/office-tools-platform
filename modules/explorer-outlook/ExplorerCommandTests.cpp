// SPDX-License-Identifier: MIT
#include <windows.h>
#include <shobjidl.h>
#include <wrl/client.h>
#include <cwchar>
using Microsoft::WRL::ComPtr;
static const CLSID CLSID_Send={0x3f79c866,0xb17f,0x4af5,{0x9d,0xc0,0x37,0x7d,0x12,0x48,0x72,0xd1}};
int wmain() {
    HMODULE module=LoadLibraryW(L"OfficeExplorerOutlook.dll");
    if(!module) return 1;
    auto factoryFn=reinterpret_cast<HRESULT (WINAPI*)(REFCLSID,REFIID,void**)>(GetProcAddress(module,"DllGetClassObject"));
    auto unloadFn=reinterpret_cast<HRESULT (WINAPI*)()>(GetProcAddress(module,"DllCanUnloadNow"));
    if(!factoryFn || !unloadFn || unloadFn()!=S_OK) return 2;
    ComPtr<IClassFactory> factory;
    if(FAILED(factoryFn(CLSID_Send,IID_PPV_ARGS(&factory)))) return 3;
    ComPtr<IExplorerCommand> command;
    if(FAILED(factory->CreateInstance(nullptr,IID_PPV_ARGS(&command))) || unloadFn()!=S_FALSE) return 4;
    PWSTR title=nullptr;
    HRESULT hr=command->GetTitle(nullptr,&title);
    bool match=SUCCEEDED(hr) && title && wcscmp(title,L"Отправить через Outlook")==0;
    CoTaskMemFree(title);
    if(!match) return 5;
    EXPCMDSTATE state=ECS_ENABLED;
    if(FAILED(command->GetState(nullptr,FALSE,&state)) || state!=ECS_HIDDEN) return 6;
    command.Reset(); factory.Reset();
    if(unloadFn()!=S_OK) return 7;
    FreeLibrary(module);
    return 0;
}
