#include <atlbase.h>
#include <atlcom.h>

#include <propvarutil.h>
#include <propkey.h>

#include <Shlobj.h>

#include <string>

#include "MiniExplorerWnd.h"
#include "Format.h"

CMiniExplorerWnd* GetMiniExplorer(int id);
bool ParseId(_In_z_ LPCTSTR str, int& id);
bool QueryPidl(CRegKey& reg, CComHeapPtr<ITEMIDLIST_ABSOLUTE>& spidl);

HRESULT _CreateShellLink(PCWSTR pszArguments, PCWSTR pszTitle, PCWSTR pszIconLocation, int iIcon, IShellLink** ppsl)
{
    CComPtr<IShellLink> psl;
    ATLENSURE_RETURN(SUCCEEDED(psl.CoCreateInstance(CLSID_ShellLink, NULL, CLSCTX_INPROC_SERVER)));

    // Determine our executable's file path so the task will execute this application
    WCHAR szAppPath[MAX_PATH];
    ATLENSURE_RETURN_HR(GetModuleFileName(NULL, szAppPath, ARRAYSIZE(szAppPath)), HRESULT_FROM_WIN32(GetLastError()));

    ATLVERIFY(SUCCEEDED(psl->SetPath(szAppPath)));
    ATLVERIFY(SUCCEEDED(psl->SetArguments(pszArguments)));
    if (pszIconLocation != nullptr)
        ATLVERIFY(SUCCEEDED(psl->SetIconLocation(pszIconLocation, iIcon)));

    // The title property is required on Jump List items provided as an IShellLink
    // instance.  This value is used as the display name in the Jump List.
    CComPtr<IPropertyStore> pps;
    ATLVERIFY(SUCCEEDED(psl.QueryInterface(&pps)));

    PROPVARIANT propvar;
    ATLVERIFY(SUCCEEDED(InitPropVariantFromString(pszTitle, &propvar)));
    ATLVERIFY(SUCCEEDED(pps->SetValue(PKEY_Title, propvar)));
    ATLVERIFY(SUCCEEDED(pps->Commit()));
    ATLVERIFY(SUCCEEDED(psl.QueryInterface(ppsl)));
    ATLVERIFY(SUCCEEDED(PropVariantClear(&propvar)));

    return S_OK;
}

HRESULT _CreateSeparatorLink(IShellLink** ppsl)
{
    CComPtr<IPropertyStore> pps;
    ATLENSURE_RETURN(SUCCEEDED(pps.CoCreateInstance(CLSID_ShellLink, NULL, CLSCTX_INPROC_SERVER)));

    PROPVARIANT propvar;
    ATLVERIFY(SUCCEEDED(InitPropVariantFromBoolean(TRUE, &propvar)));
    ATLVERIFY(SUCCEEDED(pps->SetValue(PKEY_AppUserModel_IsDestListSeparator, propvar)));
    ATLVERIFY(SUCCEEDED(pps->Commit()));
    ATLVERIFY(SUCCEEDED(pps.QueryInterface(ppsl)));
    ATLVERIFY(SUCCEEDED(PropVariantClear(&propvar)));

    return S_OK;
}

HRESULT _AddShellLink(IObjectCollection* poc, PCWSTR pszArguments, PCWSTR pszTitle, PCWSTR pszIconLocation, int iIcon)
{
    CComPtr<IShellLink> psl;
    ATLENSURE_RETURN(SUCCEEDED(_CreateShellLink(pszArguments, pszTitle, pszIconLocation, iIcon, &psl)));
    ATLENSURE_RETURN(SUCCEEDED(poc->AddObject(psl)));
    return S_OK;
}

HRESULT _AddSeparatorLink(IObjectCollection* poc)
{
    CComPtr<IShellLink> psl;
    ATLENSURE_RETURN(SUCCEEDED(_CreateSeparatorLink(&psl)));
    ATLENSURE_RETURN(SUCCEEDED(poc->AddObject(psl)));
    return S_OK;
}

HRESULT _AddTasksToList(ICustomDestinationList* pcdl)
{
    CComPtr<IObjectCollection> poc;
    ATLENSURE_RETURN(SUCCEEDED(poc.CoCreateInstance(CLSID_EnumerableObjectCollection, NULL, CLSCTX_INPROC)));

    ATLENSURE_RETURN(SUCCEEDED(_AddShellLink(poc, L"/Add", L"Add Favorite", nullptr, -1)));

    ATLENSURE_RETURN(SUCCEEDED(pcdl->AddUserTasks(poc)));
    return S_OK;
}

HRESULT _AddFavoritesToList(ICustomDestinationList* pcdl)
{
    CComPtr<IObjectCollection> poc;
    ATLENSURE_RETURN(SUCCEEDED(poc.CoCreateInstance(CLSID_EnumerableObjectCollection, NULL, CLSCTX_INPROC)));
    {
        CRegKey reg;
        reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

        {
            TCHAR name[1024];
            DWORD szname = 0;
            DWORD index = 0;
            while (szname = ARRAYSIZE(name), ERROR_SUCCESS == reg.EnumKey(index++, name, &szname))
            {
                int id = 0;
                if (!ParseId(name, id))
                    continue;

                CRegKey childreg;
                childreg.Open(reg, name);

                CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
                if (!QueryPidl(childreg, spidl))
                    continue;

                CComHeapPtr<wchar_t> folder_name;
                ATLVERIFY(SUCCEEDED(SHGetNameFromIDList(spidl, SIGDN_NORMALDISPLAY, &folder_name)));

                SHFILEINFO sfi = {};
                SHGetFileInfoW(reinterpret_cast<LPCWSTR>(static_cast<ITEMIDLIST_ABSOLUTE*>(spidl)), 0, &sfi, sizeof(sfi), SHGFI_PIDL | SHGFI_ICONLOCATION);

                ATLVERIFY(SUCCEEDED(_AddShellLink(poc, Format(_T("/Open %s"), name).c_str(), folder_name, sfi.szDisplayName, sfi.iIcon)));
            }
        }
    }

    // An empty category isn't allowed
    UINT count = 0;
    ATLENSURE_RETURN(SUCCEEDED(poc->GetCount(&count)));
    if (count == 0)
        return S_OK;

    ATLENSURE_RETURN(SUCCEEDED(pcdl->AppendCategory(L"Favorites", poc)));
    return S_OK;
}

HRESULT _Remove(IObjectArray* poaRemoved)
{
    UINT count = 0;
    ATLENSURE_RETURN(SUCCEEDED(poaRemoved->GetCount(&count)));

    CRegKey reg;
    reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

    for (UINT i = 0; i < count; ++i)
    {
        CComPtr<IShellLink> psl;
        if (FAILED(poaRemoved->GetAt(i, IID_PPV_ARGS(&psl))))
            continue;

        WCHAR args[100] = {};
        if (FAILED(psl->GetArguments(args, ARRAYSIZE(args))))
            continue;

        const int offset = 6;
        if (_wcsnicmp(args, L"/Open ", offset) == 0)
        {
            int id = 0;
            if (!ParseId(args + offset, id))
                continue;

            CMiniExplorerWnd* wnd = GetMiniExplorer(id);
            if (wnd != nullptr)
                wnd->MakeMRU();

            reg.RecurseDeleteKey(args + offset);
        }
    }

    return S_OK;
}

void CreateJumpList()
{
    CComPtr<ICustomDestinationList> pcdl;
    if (FAILED(pcdl.CoCreateInstance(CLSID_DestinationList, nullptr, CLSCTX_INPROC_SERVER)))
        return;

    //pcdl->SetAppID(L"MiniExplorer.1");

    UINT cMinSlots;
    CComPtr<IObjectArray> poaRemoved;
    if (FAILED(pcdl->BeginList(&cMinSlots, IID_PPV_ARGS(&poaRemoved))))
        return;
    ATLVERIFY(SUCCEEDED(_Remove(poaRemoved)));
    ATLVERIFY(SUCCEEDED(_AddTasksToList(pcdl)));
    ATLVERIFY(SUCCEEDED(_AddFavoritesToList(pcdl)));
    ATLVERIFY(SUCCEEDED(pcdl->CommitList()));
}
