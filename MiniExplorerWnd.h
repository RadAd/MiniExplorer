#pragma once

#include <atlbase.h>
#include <atlwin.h>
#include <atltypes.h>
#include <atlapp.h>
#include <atlcrack.h>

#include <Shlobj.h>

#include <set>

inline HRESULT ClonePidl(PCUIDLIST_ABSOLUTE pidl, _Outptr_ PIDLIST_ABSOLUTE* ppidl)
{
    *ppidl = ILCloneFull(pidl);
    return *ppidl != nullptr ? S_OK : E_OUTOFMEMORY;
}

inline HRESULT CombinePidl(PCIDLIST_ABSOLUTE pidlParent, PCUIDLIST_RELATIVE pidlChild, _Outptr_ PIDLIST_ABSOLUTE* ppidl)
{
    *ppidl = ILCombine(pidlParent, pidlChild);
    return *ppidl != nullptr ? S_OK : E_OUTOFMEMORY;
}

template <class T>
class Registered
{
public:
    Registered(T* pThis)
        : m_pThis(pThis)
    {
        ATLVERIFY(m_pThis != nullptr);
        if (m_pThis != nullptr)
            s_registry.insert(m_pThis);
    }

    ~Registered()
    {
        ATLVERIFY(m_pThis != nullptr);
        s_registry.erase(m_pThis);
    }

    static const std::set<T*>& get() { return s_registry; }

private:
    T* m_pThis;
    static std::set<T*> s_registry;
};

typedef CWinTraits<WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_THICKFRAME | WS_CLIPCHILDREN | WS_CLIPSIBLINGS, WS_EX_ACCEPTFILES | WS_EX_APPWINDOW /*| WS_EX_TOOLWINDOW*/>		CMiniExplorerTraits;

struct MiniExplorerSettings
{
    FOLDERVIEWMODE ViewMode;
    FOLDERFLAGS flags;
    int iIconSize;
    bool bHideShortcutArrows;
};

class CMiniExplorerWnd : public CWindowImpl<CMiniExplorerWnd, CWindow, CMiniExplorerTraits>,
    public Registered<CMiniExplorerWnd>
{
public:
    static LPCTSTR GetWndCaption()
    {
        return _T("Mini Explorer");
    }

    CMiniExplorerWnd(int id, CComPtr<IShellFolder> pShellFolder, PCUIDLIST_ABSOLUTE pidl)
        : Registered<CMiniExplorerWnd>(this)
        , m_id(id), m_pShellFolder(pShellFolder)
        , m_dwCookie(0)
    {
        ATLVERIFY(m_pShellFolder != nullptr);
        ATLVERIFY(SUCCEEDED(ClonePidl(pidl, &m_pidl)));
    }

    ~CMiniExplorerWnd()
    {
        if (m_hIcon != NULL)
            DestroyIcon(m_hIcon);
    }

    BEGIN_MSG_MAP(CMiniExplorerWnd)
        MSG_WM_CREATE(OnCreate)
        MSG_WM_DESTROY(OnDestroy)
        MSG_WM_ENDSESSION(OnEndSession)
        MSG_WM_SIZE(OnSize)
        MSG_WM_ENTERSIZEMOVE(OnEnterSizeMove)
        MSG_WM_EXITSIZEMOVE(OnExitSizeMove)
        MSG_WM_SETFOCUS(OnSetFocus)
        MSG_WM_DPICHANGED(OnDpiChanged)
        MSG_WM_SETTINGCHANGE(OnSettingChange)
        MSG_WM_SYSCOMMAND(OnSysCommand)
    END_MSG_MAP()

    int GetId() const
    {
        return m_id;
    }

    // Save the folder as a favourite or in the MRU, and use that entry for this window
    void MakeFavourite();
    void MakeMRU();

    void GetPidl(_Outptr_ PIDLIST_ABSOLUTE* ppidl) const
    {
        ATLVERIFY(SUCCEEDED(ClonePidl(m_pidl, ppidl)));
    }

    // Takes ownership of the icon
    void SetFolderIcon(HICON hIcon)
    {
        SetIcon(hIcon);
        if (m_hIcon != NULL)
            DestroyIcon(m_hIcon);
        m_hIcon = hIcon;
    }

    HRESULT GetCreateResult() const
    {
        return m_hrCreate;
    }

    void OnFinalMessage(_In_ HWND /*hWnd*/) override
    {
        // If creation failed then the caller of Create still has to use and delete this
        if (SUCCEEDED(m_hrCreate))
            delete this;
    }

    HRESULT TranslateAccelerator(MSG* pmsg)
    {
        return m_pShellView->TranslateAccelerator(pmsg);
    }

private:
    void SetId(int id);
    void UpdateFavouriteMenu();
    void SetHideShortcutArrows(bool bHide);
    void ApplyTheme();
    void SaveSettings();

    int OnCreate(LPCREATESTRUCT lpCreateStruct);
    void OnDestroy();
    void OnEndSession(BOOL bEnding, UINT uLogOff);
    void OnSize(UINT nType, CSize size);
    void OnEnterSizeMove();
    void OnExitSizeMove();
    void OnSetFocus(CWindow wndOld);
    void OnDpiChanged(UINT nDpiX, UINT nDpiY, PRECT pRect);
    void OnSettingChange(UINT uFlags, LPCTSTR lpszSection);
    void OnSysCommand(UINT nID, CPoint point);

    int m_id;
    HRESULT m_hrCreate = E_FAIL;    // S_OK once OnCreate has succeeded
    HICON m_hIcon = NULL;
    bool m_bDark = false;
    bool m_bHideShortcutArrows = false;
    CComPtr<IShellFolder> m_pShellFolder;
    CComHeapPtr<ITEMIDLIST_ABSOLUTE> m_pidl;    // What the folder was opened with, as not all folders can return their own
    CComPtr<IShellView> m_pShellView;

#ifdef USE_EXPLORER_BROWSER
    CComPtr<IExplorerBrowser> m_pExplorerBrowser;
#else
    CComPtr<IShellBrowser> m_pShellBrowser;
    CWindow m_hViewWnd;
#endif

    CComPtr<DShellFolderViewEvents> m_pEvents;
    DWORD m_dwCookie;
};
