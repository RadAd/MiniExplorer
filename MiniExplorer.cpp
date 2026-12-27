#define _ATL_APARTMENT_THREADED

// https://docs.microsoft.com/en-us/windows/win32/lwef/nse-folderview
// https://github.com/pauldotknopf/WindowsSDK7-Samples/blob/master/winui/shell/appshellintegration/CustomJumpList/CustomJumpListSample.cpp

//#define USE_EXPLORER_BROWSER // https://www.codeproject.com/Articles/17809/Host-Windows-Explorer-in-your-applications-using-t

// TODO
// Store and use colours from registry

#pragma comment(linker,"/manifestdependency:\"type='win32' name='Microsoft.Windows.Common-Controls' version='6.0.0.0' processorArchitecture='*' publicKeyToken='6595b64144ccf1df' language='*'\"")

#include <atlbase.h>

#include <tchar.h>
#include <string>
#include <deque>
#include <set>
#include <vector>

#include "MiniExplorerWnd.h"
#include "Format.h"

#define CD_COMMAND_LINE 524
#define WM_PROCESS_COMMANDS (WM_APP + 1)

HWND s_MainWnd = NULL;

//EXTERN_C const GUID DECLSPEC_SELECTANY IID_IShellBrowserService = { 0XDFBC7E30L, 0XF9E5, 0x455F, 0x88, 0xF8, 0xFA, 0x98, 0xC1, 0xE4, 0x94, 0xCA };

void CreateJumpList();

DWORD QueryDWORDValue(CRegKey& reg, _In_opt_z_ LPCTSTR pszValueName, DWORD def)
{
    ATLVERIFY(ERROR_SUCCESS == reg.QueryDWORDValue(pszValueName, def));
    return def;
}

// Ids come from the command line, registry key names and jump list arguments so may not be valid
bool ParseId(_In_z_ LPCTSTR str, int& id)
{
    if (!_istdigit(str[0]))
        return false;

    LPTSTR end = nullptr;
    errno = 0;
    const long value = _tcstol(str, &end, 10);
    if (errno == ERANGE || *end != _T('\0'))
        return false;

    id = value;
    return true;
}

CMiniExplorerWnd* GetMiniExplorer(int id)
{
    for (CMiniExplorerWnd* wnd : Registered<CMiniExplorerWnd>::get())
    {
        if (wnd->GetId() == id)
            return wnd;
    }
    return nullptr;
}

void BringToFront(HWND hWnd)
{
    // SetForegroundWindow doesn't restore a minimized window
    if (IsIconic(hWnd))
        ShowWindow(hWnd, SW_RESTORE);
    SetForegroundWindow(hWnd);
}

// Read the pidl of a registry entry, returns false if it is missing or corrupt
bool QueryPidl(CRegKey& reg, CComHeapPtr<ITEMIDLIST_ABSOLUTE>& spidl)
{
    ULONG bytes = 0;
    if (reg.QueryBinaryValue(_T("pidl"), nullptr, &bytes) != ERROR_SUCCESS || bytes == 0)
        return false;

    CComHeapPtr<ITEMIDLIST_ABSOLUTE> value;
    if (!value.AllocateBytes(bytes))
        return false;
    if (reg.QueryBinaryValue(_T("pidl"), value, &bytes) != ERROR_SUCCESS)
        return false;
    if (!IDListContainerIsConsistent(value, bytes))
        return false;

    spidl.Free();
    spidl.Attach(value.Detach());
    return true;
}

bool IsSameFolder(PCUIDLIST_ABSOLUTE pidl1, PCUIDLIST_ABSOLUTE pidl2)
{
    if (pidl1 == nullptr || pidl2 == nullptr)
        return false;
    if (ILIsEqual(pidl1, pidl2))
        return true;

    // The virtual desktop has the same path as the desktop directory but different contents
    if (ILIsEmpty(pidl1) || ILIsEmpty(pidl2))
        return false;

    // A folder can be in more than one place in the shell namespace, ie under the user's files and under the drive.
    // These don't compare as equal so also check the path.
    CComHeapPtr<wchar_t> path1;
    CComHeapPtr<wchar_t> path2;
    return SUCCEEDED(SHGetNameFromIDList(pidl1, SIGDN_FILESYSPATH, &path1))
        && SUCCEEDED(SHGetNameFromIDList(pidl2, SIGDN_FILESYSPATH, &path2))
        && CompareStringOrdinal(path1, -1, path2, -1, TRUE) == CSTR_EQUAL;
}

CMiniExplorerWnd* GetMiniExplorer(PCUIDLIST_ABSOLUTE pidl)
{
    for (CMiniExplorerWnd* wnd : Registered<CMiniExplorerWnd>::get())
    {
        CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
        wnd->GetPidl(&spidl);
        if (IsSameFolder(spidl, pidl))
            return wnd;
    }
    return nullptr;
}

int Find(CRegKey& reg, PCUIDLIST_ABSOLUTE pidl, bool& isnew)
{
    std::set<int> used;
    isnew = false;

    TCHAR name[1024];
    DWORD szname = 0;
    DWORD index = 0;
    while (szname = ARRAYSIZE(name), ERROR_SUCCESS == reg.EnumKey(index++, name, &szname))
    {
        int id = 0;
        if (!ParseId(name, id))
            continue;
        used.insert(id);

        CRegKey childreg;
        childreg.Open(reg, name);

        CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
        if (QueryPidl(childreg, spidl) && IsSameFolder(pidl, spidl))
            return id;
    }
    isnew = true;
    int newid = 1;
    while (used.find(newid) != used.end())
        ++newid;
    return newid;
}

// Move id to the front of the MRU, removing the oldest entries when it is full
void AddMRU(CRegKey& reg, int id)
{
    std::vector<unsigned char> mru;
    ULONG bytes = 0;
    reg.QueryBinaryValue(_T("mru"), nullptr, &bytes);
    mru.resize(bytes / sizeof(unsigned char));
    reg.QueryBinaryValue(_T("mru"), mru.data(), &bytes);

    mru.erase(std::remove(mru.begin(), mru.end(), id), mru.end());
    const size_t maxsize = 20;
    for (size_t i = mru.size(); i > 0 && mru.size() >= maxsize; --i)
    {
        const int oldid = mru[i - 1];
        // An open window still uses its entry, so the MRU may be over size until it is closed
        if (GetMiniExplorer(-oldid) == nullptr)
        {
            // Delete the settings so they aren't picked up when the id is reused
            reg.RecurseDeleteKey(std::to_wstring(oldid).c_str());
            mru.erase(mru.begin() + (i - 1));
        }
    }
    if (id <= UCHAR_MAX)
        mru.insert(mru.begin(), static_cast<unsigned char>(id));

    reg.SetBinaryValue(_T("mru"), mru.data(), (ULONG) mru.size() * sizeof(unsigned char));
}

int DelMRU(CRegKey& reg, int id)
{
    std::vector<unsigned char> mru;
    ULONG bytes = 0;
    reg.QueryBinaryValue(_T("mru"), nullptr, &bytes);
    mru.resize(bytes / sizeof(unsigned char));
    reg.QueryBinaryValue(_T("mru"), mru.data(), &bytes);

    mru.erase(std::remove(mru.begin(), mru.end(), id), mru.end());

    reg.SetBinaryValue(_T("mru"), mru.data(), (ULONG) mru.size() * sizeof(unsigned char));

    return id;
}

HRESULT BrowseFolder(int id, CComPtr<IShellFolder> pShellFolder, PCUIDLIST_ABSOLUTE pidl, std::wstring name, HICON hIcon, const MiniExplorerSettings& settings, _In_ int nShowCmd, RECT* pRect)
{
    CMiniExplorerWnd* mainwnd = new CMiniExplorerWnd(id, pShellFolder, pidl);
    if (!mainwnd->Create(s_MainWnd, pRect, (name + L" - " + CMiniExplorerWnd::GetWndCaption()).c_str(), 0, 0, 0U, const_cast<MiniExplorerSettings*>(&settings)))
    {
        const HRESULT hr = mainwnd->GetCreateResult();
        delete mainwnd; // OnFinalMessage only deletes windows that were successfully created
        return hr;
    }
    mainwnd->SetFolderIcon(hIcon);
    mainwnd->ShowWindow(nShowCmd);
    return S_OK;
}

HRESULT BindToFolder(PCUIDLIST_ABSOLUTE pidl, _COM_Outptr_ IShellFolder** ppFolder)
{
    *ppFolder = nullptr;

    CComPtr<IShellFolder> pShellFolder;
    HRESULT hr = SHGetDesktopFolder(&pShellFolder);
    if (FAILED(hr))
        return hr;

    CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
    hr = SHGetIDListFromObject(pShellFolder, &spidl);
    if (FAILED(hr))
        return hr;

    if (ILIsEqual(pidl, spidl))
        return pShellFolder.CopyTo(ppFolder);
    else
        return pShellFolder->BindToObject(pidl, 0, IID_PPV_ARGS(ppFolder));
}

void ShowOpenError(PCUIDLIST_ABSOLUTE pidl, HRESULT hr)
{
    // The shell has already reported the error to the user
    if (hr == HRESULT_FROM_WIN32(ERROR_CANCELLED))
        return;

    CComHeapPtr<wchar_t> name;
    std::wstring msg = L"Unable to open folder.";
    if (SUCCEEDED(SHGetNameFromIDList(pidl, SIGDN_DESKTOPABSOLUTEEDITING, &name)))
        msg = msg + L"\n" + static_cast<wchar_t*>(name);
    MessageBox(NULL, msg.c_str(), CMiniExplorerWnd::GetWndCaption(), MB_ICONERROR | MB_OK);
}

HRESULT BrowseFolder(int id, PCUIDLIST_ABSOLUTE pidl, const MiniExplorerSettings& settings, _In_ int nShowCmd, RECT* pRect)
{
    ATLASSERT(pidl != nullptr);

    CComPtr<IShellFolder> pFolder;
    HRESULT hr = BindToFolder(pidl, &pFolder);
    if (FAILED(hr))
    {
        ShowOpenError(pidl, hr);
        return hr;
    }

#if 0
    CComHeapPtr<wchar_t> folder_name;
    ATLVERIFY(SUCCEEDED(SHGetNameFromIDList(pidl, SIGDN_NORMALDISPLAY, &folder_name)));

    // TODO Get hIcon

    return BrowseFolder(id, pFolder, pidl, static_cast<wchar_t*>(folder_name), NULL, ViewMode, nShowCmd, pRect);
#else
    SHFILEINFO sfi = {};
    SHGetFileInfo(reinterpret_cast<LPCTSTR>(pidl), 0, &sfi, sizeof(sfi), SHGFI_PIDL | SHGFI_DISPLAYNAME | SHGFI_ICON);

    hr = BrowseFolder(id, pFolder, pidl, sfi.szDisplayName, sfi.hIcon, settings, nShowCmd, pRect);
    if (FAILED(hr))
    {
        if (sfi.hIcon != NULL)
            DestroyIcon(sfi.hIcon);
        ShowOpenError(pidl, hr);
    }
    return hr;
#endif
}

// Make sure a saved position can still be seen, ie if a monitor has been removed
void FixPosition(CRect& rc)
{
    if (rc.left == CW_USEDEFAULT)
        return;

    // Previously the position of a minimized window could be saved, which has no useful size
    if (rc.IsRectEmpty() || (rc.left <= -32000 && rc.top <= -32000))
    {
        rc = CMiniExplorerWnd::rcDefault;
        return;
    }

    // Enough of the caption needs to be visible to be able to move the window
    const CRect caption(rc.left, rc.top, rc.right, rc.top + GetSystemMetrics(SM_CYCAPTION));
    MONITORINFO mi = {};
    mi.cbSize = sizeof(mi);
    if (!GetMonitorInfo(MonitorFromRect(caption, MONITOR_DEFAULTTONEAREST), &mi))
        return;

    const CRect work(mi.rcWork);
    CRect visible;
    visible.IntersectRect(caption, work);
    if (!visible.IsRectEmpty() && visible.Width() >= min(100, rc.Width()))
        return;

    const CSize size(min(rc.Width(), work.Width()), min(rc.Height(), work.Height()));
    const CPoint pos(max(work.left, min(rc.left, work.right - size.cx)), max(work.top, min(rc.top, work.bottom - size.cy)));
    rc = CRect(pos, size);
}

bool OpenMiniExplorer(CRegKey& regParent, LPCTSTR lpszKeyName, const int id, const int nShowCmd)
{
    ATLVERIFY(GetMiniExplorer(id) == nullptr);

    CRegKey childreg;
    if (childreg.Open(regParent, lpszKeyName) != ERROR_SUCCESS)
    {
        MessageBox(NULL, _T("No entry."), CMiniExplorerWnd::GetWndCaption(), MB_ICONERROR | MB_OK);
        return false;
    }

    CRect rc = CMiniExplorerWnd::rcDefault;
    rc.top = QueryDWORDValue(childreg, _T("top"), rc.top);
    rc.left = QueryDWORDValue(childreg, _T("left"), rc.left);
    rc.bottom = QueryDWORDValue(childreg, _T("bottom"), rc.bottom);
    rc.right = QueryDWORDValue(childreg, _T("right"), rc.right);
    FixPosition(rc);

    MiniExplorerSettings settings = {};
    settings.ViewMode = FVM_AUTO;
    settings.flags = FWF_NONE;

    settings.ViewMode = static_cast<FOLDERVIEWMODE>(QueryDWORDValue(childreg, _T("view"), settings.ViewMode));
    settings.flags = static_cast<FOLDERFLAGS>(QueryDWORDValue(childreg, _T("flags"), settings.flags));
    settings.iIconSize = static_cast<int>(QueryDWORDValue(childreg, _T("iconsize"), settings.iIconSize));

    DWORD hidearrows = 0;   // Entries from previous versions don't have this
    childreg.QueryDWORDValue(_T("hidearrows"), hidearrows);
    settings.bHideShortcutArrows = hidearrows != 0;

    CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
    if (!QueryPidl(childreg, spidl))
    {
        childreg.Close();
        regParent.RecurseDeleteKey(lpszKeyName);
        return false;
    }
    else
    {
        return SUCCEEDED(BrowseFolder(id, spidl, settings, nShowCmd, &rc));
    }
}

// Fails with ERROR_CANCELLED if cancelled
HRESULT PickFolder(_Outptr_ PIDLIST_ABSOLUTE* ppidl)
{
    *ppidl = nullptr;

    CComPtr<IFileOpenDialog> pDialog;
    HRESULT hr = pDialog.CoCreateInstance(CLSID_FileOpenDialog);
    if (FAILED(hr))
        return hr;

    // Allow folders that aren't in the file system, ie Applications
    FILEOPENDIALOGOPTIONS options = 0;
    ATLVERIFY(SUCCEEDED(pDialog->GetOptions(&options)));
    ATLVERIFY(SUCCEEDED(pDialog->SetOptions(options | FOS_PICKFOLDERS | FOS_ALLNONSTORAGEITEMS | FOS_DONTADDTORECENT)));
    ATLVERIFY(SUCCEEDED(pDialog->SetTitle(L"Select a folder to open")));

    hr = pDialog->Show(NULL);
    if (FAILED(hr))
        return hr;

    CComPtr<IShellItem> pItem;
    hr = pDialog->GetResult(&pItem);
    if (FAILED(hr))
        return hr;

    return SHGetIDListFromObject(pItem, ppidl);
}

bool AddMiniExplorer(_In_ int nShowCmd)
{
    CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
    if (SUCCEEDED(PickFolder(&spidl)))
    {
        // Process any favourites removed from the jump list first, otherwise adding one of them again would be undone
        CreateJumpList();

        CMiniExplorerWnd* wnd = GetMiniExplorer(spidl);
        if (wnd != nullptr && wnd->GetId() >= 0)
        {
            // Window is already a favourite
            BringToFront(*wnd);
        }
        else
        {
            // TODO Could check in MRU for existing settings - open window then change its id

            CRegKey reg;
            reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

            bool isnew = false;
            const int id = Find(reg, spidl, isnew);

            if (wnd != nullptr)
                wnd->MakeFavourite();
            else if (isnew)
            {
                const std::wstring name = std::to_wstring(id);

                CRegKey regChild;
                regChild.Create(reg, name.c_str());

                ATLVERIFY(ERROR_SUCCESS == regChild.SetBinaryValue(_T("pidl"), reinterpret_cast<BYTE*>(static_cast<PIDLIST_ABSOLUTE>(spidl)), ILGetSize(spidl)));

                MiniExplorerSettings settings = {};
                settings.ViewMode = FVM_AUTO;
                settings.flags = FWF_NONE;
                if (FAILED(BrowseFolder(id, spidl, settings, nShowCmd, nullptr)))
                {
                    regChild.Close();
                    reg.RecurseDeleteKey(name.c_str());
                }
            }
            else
            {
                const std::wstring name = std::to_wstring(id);
                OpenMiniExplorer(reg, name.c_str(), id, SW_SHOW);
            }
        }

        return true;
    }
    else
        return false;
}

bool OpenFavourite(PCUIDLIST_ABSOLUTE pidl)
{
    ATLASSERT(pidl != nullptr);

    CRegKey reg;
    reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

    bool isnew = false;
    const int id = Find(reg, pidl, isnew);
    if (isnew)
        return false;

    CMiniExplorerWnd* wnd = GetMiniExplorer(id);
    if (wnd != nullptr)
    {
        BringToFront(*wnd);
        return true;
    }
    else
    {
        std::wstring name = std::to_wstring(id);
        // It is a favourite even if it failed to open, so don't let the caller try again as an MRU
        OpenMiniExplorer(reg, name.c_str(), id, SW_SHOW);
        return true;
    }
}

void OpenMRU(PCUIDLIST_ABSOLUTE pidl, const MiniExplorerSettings& settings)
{
    ATLASSERT(pidl != nullptr);

    CRegKey reg;
    reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\MRU"));

    CMiniExplorerWnd* wnd = GetMiniExplorer(pidl);
    if (wnd != nullptr)
    {
        BringToFront(*wnd);
        const int id = wnd->GetId();
        if (id < 0)
            AddMRU(reg, -id);
    }
    else
    {
        // Check it is a folder that can be opened before changing the MRU
        CComPtr<IShellFolder> pFolder;
        const HRESULT hr = BindToFolder(pidl, &pFolder);
        if (FAILED(hr))
        {
            ShowOpenError(pidl, hr);
            return;
        }

        bool isnew = false;
        const int id = Find(reg, pidl, isnew);
        AddMRU(reg, id);

        if (isnew)
        {
            CRegKey regwnd;
            ATLVERIFY(ERROR_SUCCESS == regwnd.Create(HKEY_CURRENT_USER, Format(_T("Software\\RadSoft\\MiniExplorer\\MRU\\%d"), id).c_str()));
            ATLVERIFY(ERROR_SUCCESS == regwnd.SetBinaryValue(_T("pidl"), reinterpret_cast<const BYTE*>(pidl), ILGetSize(pidl)));
            BrowseFolder(-id, pidl, settings, SW_SHOW, nullptr);
        }
        else
        {
            std::wstring name = std::to_wstring(id);
            OpenMiniExplorer(reg, name.c_str(), -id, SW_SHOW);
        }
    }
}

bool ParseCommandLine(_In_ PCWSTR lpCmdLine, _In_ int nShowCmd)
{
    int argc = 0;
    LPWSTR* argv = CommandLineToArgvW(lpCmdLine, &argc);
    if (argv == nullptr)
        return false;

    if (argc > 1 && _wcsicmp(argv[1], _T("/Add")) == 0)
    {
        if (AddMiniExplorer(SW_SHOW))
        {
            CreateJumpList();
            return true;
        }
        else
            return false;
    }
    else if (argc > 2 && _wcsicmp(argv[1], _T("/Open")) == 0)
    {
        CreateJumpList();

        int id = 0;
        if (!ParseId(argv[2], id))
        {
            MessageBox(NULL, _T("No entry."), CMiniExplorerWnd::GetWndCaption(), MB_ICONERROR | MB_OK);
            return false;
        }

        CMiniExplorerWnd* wnd = GetMiniExplorer(id);

        if (wnd == nullptr)
        {
            CRegKey reg;
            reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

            if (!OpenMiniExplorer(reg, argv[2], id, nShowCmd))
                return false;
        }
        else
        {
            BringToFront(*wnd);
        }

        return true;
    }
    else if (argc == 2)
    {
        LPWSTR directory = argv[1];

        // Fix name - if you entered the trailing slash followed by a quote
        // it gets interpreted as just a quote ie '"C:\"' becomes 'C:"'
        // If that happens we just remove the trailing quote
        const size_t len = wcslen(directory);
        if (len > 0 && directory[len - 1] == _T('"'))
            directory[len - 1] = _T('\0');

        CComPtr<IShellFolder> pShellFolder;
        ATLVERIFY(SUCCEEDED(SHGetDesktopFolder(&pShellFolder)));

        CComQIPtr<IBindCtx> pBindCtx(pShellFolder);
        CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
        if (directory[0] != _T('\0'))
            pShellFolder->ParseDisplayName(NULL, pBindCtx, directory, nullptr, &spidl, nullptr);

        if (!spidl)
        {
            MessageBox(NULL, _T("Error parsing name."), CMiniExplorerWnd::GetWndCaption(), MB_ICONERROR | MB_OK);
        }
        else
        {
            if (!OpenFavourite(spidl))
            {
                MiniExplorerSettings settings = {};
                settings.ViewMode = FVM_AUTO;
                settings.flags = FWF_NONE;
                OpenMRU(spidl, settings);
            }
        }

        return true;
    }
    else if (argc == 1)
    {
        CreateJumpList();

        CRegKey reg;
        reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

        // Get all the names first as OpenMiniExplorer can delete a key, which would upset the enumeration
        std::vector<std::wstring> names;
        TCHAR szName[1024];
        DWORD szname = 0;
        DWORD index = 0;
        while (szname = ARRAYSIZE(szName), ERROR_SUCCESS == reg.EnumKey(index++, szName, &szname))
            names.push_back(szName);

        for (const std::wstring& name : names)
        {
            int id = 0;
            if (!ParseId(name.c_str(), id))
                continue;

            CMiniExplorerWnd* wnd = GetMiniExplorer(id);

            if (wnd == nullptr)
                OpenMiniExplorer(reg, name.c_str(), id, nShowCmd);
        }

        if (Registered<CMiniExplorerWnd>::get().empty())
        {
            CComPtr<IShellFolder> pShellFolder;
            ATLVERIFY(SUCCEEDED(SHGetDesktopFolder(&pShellFolder)));

            CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
            ATLVERIFY(SUCCEEDED(SHGetIDListFromObject(pShellFolder, &spidl)));

            MiniExplorerSettings settings = {};
            settings.ViewMode = FVM_AUTO;
            settings.flags = FWF_NONE;
            OpenMRU(spidl, settings);
        }

        return true;
    }
    else
        return false;
}

class CMainWnd :
    public CWindowImpl<CMainWnd, CWindow, CFrameWinTraits>
{
public:
    DECLARE_WND_CLASS(_T("MINI_EXPLORER"))

    static LPCTSTR GetWndCaption()
    {
        return _T("Mini Explorer");
    }

    BEGIN_MSG_MAP(CMainWnd)
        MSG_WM_CLOSE(OnClose)
        MSG_WM_COPYDATA(OnCopyData)
        MESSAGE_HANDLER_EX(WM_PROCESS_COMMANDS, OnProcessCommands)
    END_MSG_MAP()

    bool HasPendingCommands() const
    {
        return !m_commands.empty();
    }

private:
    // Bring the top explorer window to the front
    static void ActivateMiniExplorer()
    {
        for (HWND hWnd = ::GetTopWindow(NULL); hWnd != NULL; hWnd = ::GetWindow(hWnd, GW_HWNDNEXT))
        {
            for (CMiniExplorerWnd* wnd : Registered<CMiniExplorerWnd>::get())
            {
                if (*wnd == hWnd)
                {
                    BringToFront(hWnd);
                    return;
                }
            }
        }
    }

    void OnClose()
    {
        // This window is hidden and owns the explorer windows, so closing it would close all of them
    }

    BOOL OnCopyData(CWindow wnd, PCOPYDATASTRUCT pCopyDataStruct)
    {
        // This can come from any process so check it is valid
        if (pCopyDataStruct == nullptr || pCopyDataStruct->dwData != CD_COMMAND_LINE
            || pCopyDataStruct->lpData == nullptr || pCopyDataStruct->cbData % sizeof(WCHAR) != 0)
            return FALSE;

        const WCHAR* data = static_cast<const WCHAR*>(pCopyDataStruct->lpData);
        const std::wstring cmdline(data, wcsnlen(data, pCopyDataStruct->cbData / sizeof(WCHAR)));
        if (cmdline.empty())
            return FALSE;

        // Don't process it here as the sender is blocked until this returns.
        // The lock keeps this process running until it is processed, even if all the windows are closed.
        // If there were no other locks then the last window has closed and this process is about to exit.
        // Note GetLockCount can't be used as it is always zero for an exe module.
        if (_pAtlModule->Lock() <= 1 || !PostMessage(WM_PROCESS_COMMANDS))
        {
            _pAtlModule->Unlock();
            return FALSE;
        }
        m_commands.push_back(cmdline);

        SetForegroundWindow(m_hWnd);
        return TRUE;
    }

    LRESULT OnProcessCommands(UINT /*uMsg*/, WPARAM /*wParam*/, LPARAM /*lParam*/)
    {
        if (!m_commands.empty())
        {
            const std::wstring cmdline = m_commands.front();
            m_commands.pop_front();
            ::ParseCommandLine(cmdline.c_str(), SW_SHOW);

            // OnCopyData made this window the foreground window, but it is hidden so don't leave it there
            if (GetForegroundWindow() == m_hWnd)
                ActivateMiniExplorer();

            _pAtlModule->Unlock();
        }
        return 0;
    }

    std::deque<std::wstring> m_commands;
};

class CModule : public ATL::CAtlExeModuleT< CModule >
{
public:
    static HRESULT InitializeCom() throw()
    {
        return OleInitialize(NULL);
    }

    static void UninitializeCom() throw()
    {
        OleUninitialize();
    }

    HRESULT PreMessageLoop(_In_ int nShowCmd) throw()
    {
        SetThreadDpiAwarenessContext(DPI_AWARENESS_CONTEXT_PER_MONITOR_AWARE_V2);

        // An instance may not accept the command line, ie it is running as administrator or is exiting.
        // If none do then carry on as a new instance.
        HWND hWnd = NULL;
        while ((hWnd = FindWindowEx(NULL, hWnd, CMainWnd::GetWndClassInfo().m_wc.lpszClassName, nullptr)) != NULL)
        {
            COPYDATASTRUCT cds;
            cds.dwData = CD_COMMAND_LINE;
            cds.lpData = GetCommandLine();
            cds.cbData = (DWORD) (_tcslen(GetCommandLine()) + 1) * sizeof(TCHAR);

            // This process was started by the user so can pass on the right to bring a window to the front
            DWORD pid = 0;
            GetWindowThreadProcessId(hWnd, &pid);
            AllowSetForegroundWindow(pid);

            // Don't wait forever for an instance that isn't responding
            DWORD_PTR accepted = FALSE;
            if (SendMessageTimeout(hWnd, WM_COPYDATA, NULL, (LPARAM) &cds, SMTO_ABORTIFHUNG, 5000, &accepted) && accepted)
                return S_FALSE;
        }

        //AtlInitCommonControls(0xFFFF);

        CMainWnd* main_wnd = new CMainWnd();
        s_MainWnd = main_wnd->Create(NULL);

        // Hold a lock so that a window that fails to open doesn't post a WM_QUIT
        // when its objects are released, which would close the other windows
        Lock();
        ::ParseCommandLine(GetCommandLine(), nShowCmd);
        const bool opened = !Registered<CMiniExplorerWnd>::get().empty() || main_wnd->HasPendingCommands();
        Unlock();

        // Without a window there would be no way for the user to exit
        if (!opened)
        {
            m_bDelayShutdown = false;   // No other threads to wait for
            return S_FALSE;
        }

        HRESULT hr = __super::PreMessageLoop(nShowCmd);
        if (FAILED(hr))
            return hr;

        return S_OK;
    }

    void RunMessageLoop() throw()
    {
        MSG msg;
        while (GetMessage(&msg, 0, 0, 0) > 0)
        {
            CMiniExplorerWnd* pMiniExplorerWnd = nullptr;
            for (CMiniExplorerWnd* wnd : Registered<CMiniExplorerWnd>::get())
            {
                if (*wnd == msg.hwnd || wnd->IsChild(msg.hwnd))
                {
                    pMiniExplorerWnd = wnd;
                    break;
                }
            }

            if (pMiniExplorerWnd == nullptr || pMiniExplorerWnd->TranslateAccelerator(&msg) != S_OK)
            {
                TranslateMessage(&msg);
                DispatchMessage(&msg);
            }
        }
    }
};

CModule _AtlModule;

int APIENTRY _tWinMain(_In_ HINSTANCE hInstance, _In_opt_ HINSTANCE hPrevInstance, _In_ LPTSTR lpCmdLine, _In_ int nShowCmd)
{
    int r = _AtlModule.WinMain(nShowCmd);
    return r;
}
