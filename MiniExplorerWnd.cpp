#include "MiniExplorerWnd.h"

#include <dwmapi.h>
#include <shdispid.h>
#include <propvarutil.h>
#include <uxtheme.h>

#include <string>

#include "Trace.h"

#pragma comment(lib, "comctl32.lib")
#pragma comment(lib, "dwmapi.lib")
#pragma comment(lib, "uxtheme.lib")

std::wstring StringFromCLSID(REFCLSID rclsid)
{
    CComHeapPtr<OLECHAR> lpsz;
    ATLVERIFY(SUCCEEDED(::StringFromCLSID(rclsid, &lpsz)));
    return static_cast<const OLECHAR*>(lpsz);
}

inline void SetWindowBlur(HWND hWnd, bool bEnabled)
{
    const HINSTANCE hModule = GetModuleHandle(TEXT("user32.dll"));
    if (hModule)
    {
        typedef enum _ACCENT_STATE {
            ACCENT_DISABLED,
            ACCENT_ENABLE_GRADIENT,
            ACCENT_ENABLE_TRANSPARENTGRADIENT,
            ACCENT_ENABLE_BLURBEHIND,
            ACCENT_ENABLE_ACRYLICBLURBEHIND,
            ACCENT_INVALID_STATE
        } ACCENT_STATE;
        struct ACCENTPOLICY
        {
            ACCENT_STATE nAccentState;
            DWORD nFlags;
            DWORD nColor;
            DWORD nAnimationId;
        };
        typedef enum _WINDOWCOMPOSITIONATTRIB {
            WCA_UNDEFINED = 0,
            WCA_NCRENDERING_ENABLED = 1,
            WCA_NCRENDERING_POLICY = 2,
            WCA_TRANSITIONS_FORCEDISABLED = 3,
            WCA_ALLOW_NCPAINT = 4,
            WCA_CAPTION_BUTTON_BOUNDS = 5,
            WCA_NONCLIENT_RTL_LAYOUT = 6,
            WCA_FORCE_ICONIC_REPRESENTATION = 7,
            WCA_EXTENDED_FRAME_BOUNDS = 8,
            WCA_HAS_ICONIC_BITMAP = 9,
            WCA_THEME_ATTRIBUTES = 10,
            WCA_NCRENDERING_EXILED = 11,
            WCA_NCADORNMENTINFO = 12,
            WCA_EXCLUDED_FROM_LIVEPREVIEW = 13,
            WCA_VIDEO_OVERLAY_ACTIVE = 14,
            WCA_FORCE_ACTIVEWINDOW_APPEARANCE = 15,
            WCA_DISALLOW_PEEK = 16,
            WCA_CLOAK = 17,
            WCA_CLOAKED = 18,
            WCA_ACCENT_POLICY = 19,
            WCA_FREEZE_REPRESENTATION = 20,
            WCA_EVER_UNCLOAKED = 21,
            WCA_VISUAL_OWNER = 22,
            WCA_LAST = 23
        } WINDOWCOMPOSITIONATTRIB;
        struct WINCOMPATTRDATA
        {
            WINDOWCOMPOSITIONATTRIB nAttribute;
            PVOID pData;
            ULONG ulDataSize;
        };
        typedef BOOL(WINAPI* pSetWindowCompositionAttribute)(HWND, WINCOMPATTRDATA*);
        const pSetWindowCompositionAttribute SetWindowCompositionAttribute = (pSetWindowCompositionAttribute)GetProcAddress(hModule, "SetWindowCompositionAttribute");
        if (SetWindowCompositionAttribute)
        {
            ACCENTPOLICY policy = { bEnabled ? ACCENT_ENABLE_ACRYLICBLURBEHIND : ACCENT_DISABLED, 0, 0x80000000, 0 };
            //ACCENTPOLICY policy = { ACCENT_ENABLE_BLURBEHIND };
            WINCOMPATTRDATA data = { WCA_ACCENT_POLICY, &policy, sizeof(ACCENTPOLICY) };
            SetWindowCompositionAttribute(hWnd, &data);
            //DwmSetWindowAttribute(hWnd, WCA_ACCENT_POLICY, &policy, sizeof(ACCENTPOLICY));
        }
        //FreeLibrary(hModule);
    }
}

bool IsHighContrast()
{
    HIGHCONTRAST hc = {};
    hc.cbSize = sizeof(hc);
    return SystemParametersInfo(SPI_GETHIGHCONTRAST, sizeof(hc), &hc, 0) && (hc.dwFlags & HCF_HIGHCONTRASTON);
}

// The app mode in Settings > Personalization > Colors
bool IsDarkTheme()
{
    // High contrast themes have their own system colours
    if (IsHighContrast())
        return false;

    DWORD light = 1;    // Windows uses light if there is no setting
    CRegKey reg;
    if (reg.Open(HKEY_CURRENT_USER, _T("Software\\Microsoft\\Windows\\CurrentVersion\\Themes\\Personalize"), KEY_READ) == ERROR_SUCCESS)
        reg.QueryDWORDValue(_T("AppsUseLightTheme"), light);
    return light == 0;
}

// Menus only follow the theme if the process asks for it, but there is no documented way to do that
void SetMenuTheme(bool bDark)
{
    // These are only known by ordinal, so don't use them on a version of Windows where they could be something else
    typedef LONG(WINAPI* pRtlGetVersion)(OSVERSIONINFOW*);
    const pRtlGetVersion RtlGetVersion = (pRtlGetVersion) GetProcAddress(GetModuleHandle(TEXT("ntdll.dll")), "RtlGetVersion");
    OSVERSIONINFOW version = { sizeof(version) };
    if (RtlGetVersion == nullptr || RtlGetVersion(&version) != 0 || version.dwMajorVersion < 10 || version.dwBuildNumber < 18362)
        return;

    enum PreferredAppMode { Default, AllowDark, ForceDark, ForceLight };
    typedef PreferredAppMode(WINAPI* pSetPreferredAppMode)(PreferredAppMode);
    typedef void(WINAPI* pFlushMenuThemes)();
    const HMODULE hModule = GetModuleHandle(TEXT("uxtheme.dll"));
    const pSetPreferredAppMode SetPreferredAppMode = (pSetPreferredAppMode) GetProcAddress(hModule, MAKEINTRESOURCEA(135));
    const pFlushMenuThemes FlushMenuThemes = (pFlushMenuThemes) GetProcAddress(hModule, MAKEINTRESOURCEA(136));
    if (SetPreferredAppMode != nullptr && FlushMenuThemes != nullptr)
    {
        SetPreferredAppMode(bDark ? ForceDark : ForceLight);
        FlushMenuThemes();
    }
}

#define SM_FAVOURITE 1236
#define SM_OPEN_IN_EXPLORER 1234
#define SM_OPEN_UP 1235
#define SM_HIDE_SHORTCUT_ARROWS 1237

int Find(CRegKey& reg, PCUIDLIST_ABSOLUTE pidl, bool& isnew);
void AddMRU(CRegKey& reg, int id);
bool OpenFavourite(PCUIDLIST_ABSOLUTE pidl);
void OpenMRU(PCUIDLIST_ABSOLUTE pidl, const MiniExplorerSettings& settings);
void CreateJumpList();

MiniExplorerSettings GetSettings(IShellView* pShellView)
{
    MiniExplorerSettings settings = {};
    settings.ViewMode = FVM_AUTO;
    settings.flags = FWF_NONE;

    if (pShellView != nullptr)
    {
        //CComQIPtr<IFolderView> pFolderView(pShellView);
        CComQIPtr<IFolderView2> pFolderView2(pShellView);

        if (pFolderView2)
        {
            ATLVERIFY(SUCCEEDED(pFolderView2->GetViewModeAndIconSize(&settings.ViewMode, &settings.iIconSize)));

            DWORD FolderFlags = FWF_NONE;
            if (SUCCEEDED(pFolderView2->GetCurrentFolderFlags(&FolderFlags)))
                settings.flags = static_cast<FOLDERFLAGS>(FolderFlags);
        }
#if 0
        else if (pFolderView)
        {
            UINT ViewMode = 0;
            ATLVERIFY(SUCCEEDED(pFolderView->GetCurrentViewMode(&ViewMode)));
            settings.ViewMode = static_cast<FOLDERVIEWMODE>(ViewMode);

            // TODO Missing flags
        }
#endif
        else
        {
            FOLDERSETTINGS fs = {};
            fs.ViewMode = FVM_AUTO;
            fs.fFlags = FWF_NONE;
            ATLVERIFY(SUCCEEDED(pShellView->GetCurrentInfo(&fs)));
            settings.ViewMode = static_cast<FOLDERVIEWMODE>(fs.ViewMode);
            settings.flags = static_cast<FOLDERFLAGS>(fs.fFlags);
        }
    }

    return settings;
}

// The header sends its notifications to the listview, which has no option for the header text colour
LRESULT CALLBACK ListViewSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
{
    const bool bDark = dwRefData != 0;
    switch (uMsg)
    {
    case WM_NOTIFY:
        {
            const NMHDR* pHdr = reinterpret_cast<const NMHDR*>(lParam);
            if (bDark && pHdr->code == NM_CUSTOMDRAW && pHdr->hwndFrom == ListView_GetHeader(hWnd))
            {
                const NMCUSTOMDRAW* pDraw = reinterpret_cast<const NMCUSTOMDRAW*>(lParam);
                switch (pDraw->dwDrawStage)
                {
                case CDDS_PREPAINT:
                    return CDRF_NOTIFYITEMDRAW;

                case CDDS_ITEMPREPAINT:
                    SetTextColor(pDraw->hdc, RGB(250, 250, 250));
                    return CDRF_DODEFAULT;
                }
            }
        }
        break;

    case WM_NCDESTROY:
        RemoveWindowSubclass(hWnd, ListViewSubclassProc, uIdSubclass);
        break;
    }
    return DefSubclassProc(hWnd, uMsg, wParam, lParam);
}

// The listview asks the view for the overlay of each item, and there is no option to exclude the shortcut arrow
LRESULT CALLBACK ViewSubclassProc(HWND hWnd, UINT uMsg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData)
{
    const bool bHideShortcutArrows = dwRefData != 0;
    if (uMsg == WM_NCDESTROY)
        RemoveWindowSubclass(hWnd, ViewSubclassProc, uIdSubclass);

    const LRESULT result = DefSubclassProc(hWnd, uMsg, wParam, lParam);

    if (bHideShortcutArrows && uMsg == WM_NOTIFY && reinterpret_cast<const NMHDR*>(lParam)->code == LVN_GETDISPINFOW)
    {
        static const int link = SHGetIconOverlayIndex(nullptr, IDO_SHGIOI_LINK);
        LVITEMW& item = reinterpret_cast<NMLVDISPINFOW*>(lParam)->item;
        if ((item.mask & LVIF_STATE) && link > 0 && (item.state & LVIS_OVERLAYMASK) == INDEXTOOVERLAYMASK(link))
            item.state &= ~LVIS_OVERLAYMASK;
    }
    return result;
}

void FixListViewHeader(HWND hViewWnd)
{
    CWindow hListView = FindWindowEx(hViewWnd, NULL, WC_LISTVIEW, nullptr);
    if (hListView)
    {
        // ListView isn't correctly removing the header when not in details mode
        LONG style = hListView.GetWindowLong(GWL_STYLE);
        if (ListView_GetView(hListView) != LV_VIEW_DETAILS)
            style |= LVS_NOCOLUMNHEADER;
        else
            style &= ~LVS_NOCOLUMNHEADER;
        hListView.SetWindowLong(GWL_STYLE, style);

        const bool bDark = IsDarkTheme();
        SetWindowSubclass(hListView, ListViewSubclassProc, 0, bDark);   // Only updates the data if already subclassed
        SetWindowTheme(hListView, bDark ? L"DarkMode_Explorer" : L"Explorer", nullptr);    // For the scroll bars
        const HWND hHeader = ListView_GetHeader(hListView);
        if (hHeader != NULL)
            SetWindowTheme(hHeader, bDark ? L"DarkMode_ItemsView" : nullptr, nullptr);
    }
}

template <class T>
std::set<T*> Registered<T>::s_registry;

class CShellBrowser :
    public CComObjectRootEx<ATL::CComSingleThreadModel>,
    public IShellBrowser,
    public IServiceProvider
{
    BEGIN_COM_MAP(CShellBrowser)
        COM_INTERFACE_ENTRY_IID(IID_IUnknown, IOleWindow)
        COM_INTERFACE_ENTRY(IOleWindow)
        COM_INTERFACE_ENTRY(IShellBrowser)
        COM_INTERFACE_ENTRY(IServiceProvider)
    END_COM_MAP()

public:
    void Init(HWND hWnd, int id, PCUIDLIST_ABSOLUTE pidl)
    {
        m_hWnd = hWnd;
        m_id = id;
        m_pidl.Free();
        ATLVERIFY(SUCCEEDED(ClonePidl(pidl, &m_pidl)));
    }

    // IOleWindow

    STDMETHOD(GetWindow)(
        /* [out] */ __RPC__deref_out_opt HWND* phwnd) override
    {
        TRACE(__FUNCTIONW__ _T(" %p\n"), phwnd);
        if (!phwnd)
            return E_INVALIDARG;

        *phwnd = m_hWnd;
        return S_OK;
    }

    STDMETHOD(ContextSensitiveHelp)(
        /* [in] */ BOOL fEnterMode) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    // IShellBrowser

    STDMETHOD(InsertMenusSB)(
        _In_ HMENU hmenuShared, _Inout_ LPOLEMENUGROUPWIDTHS lpMenuWidths) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    STDMETHOD(SetMenuSB)(
        _In_opt_ HMENU hmenuShared, _In_opt_ HOLEMENU holemenuRes, _In_opt_ HWND hwndActiveObject) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    STDMETHOD(RemoveMenusSB)(
        _In_ HMENU hmenuShared) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    STDMETHOD(SetStatusTextSB)(
        _In_opt_ LPCWSTR pszStatusText) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    STDMETHOD(EnableModelessSB)(
        BOOL fEnable) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return S_OK;
    }

    STDMETHOD(TranslateAcceleratorSB)(
        _In_ MSG* pmsg, WORD wID) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    STDMETHOD(BrowseObject)(
        _In_opt_ PCUIDLIST_RELATIVE pidl, UINT wFlags) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        if (!(GetKeyState(VK_SHIFT) & 0x8000))
        {
            if (pidl != nullptr)
            {
                const MiniExplorerSettings settings = GetSettings(m_pShellView);

                if (wFlags & SBSP_RELATIVE)
                {
                    CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
                    const HRESULT hr = CombinePidl(m_pidl, pidl, &spidl);
                    if (FAILED(hr))
                        return hr;

                    if (!OpenFavourite(spidl))
                        OpenMRU(spidl, settings);
                }
                else /* SBSP_ABSOLUTE */
                {
                    if (!OpenFavourite(pidl))
                        OpenMRU(pidl, settings);
                }
            }

            return S_OK;
        }
        else
            return E_NOTIMPL;
    }

    STDMETHOD(GetViewStateStream)(
        DWORD grfMode, _Out_ IStream** ppStrm) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
#if 1
        if (ppStrm != nullptr)
        {
            const std::wstring keyname =  m_id >= 0
                ? Format(_T("Software\\RadSoft\\MiniExplorer\\Windows\\%d"), m_id)
                : Format(_T("Software\\RadSoft\\MiniExplorer\\MRU\\%d"), -m_id);
            *ppStrm = SHOpenRegStream2(HKEY_CURRENT_USER, keyname.c_str(), _T("state"), grfMode);
            //ATLVERIFY(*ppStrm != nullptr);
            return *ppStrm != nullptr ? S_OK : E_FAIL;
        }
        else
#endif
        return E_NOTIMPL;
    }

    STDMETHOD(GetControlWindow)(
        UINT id, _Out_opt_ HWND* phwnd) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        if (phwnd != nullptr)
            *phwnd = NULL;
        return S_OK;
    }

    STDMETHOD(SendControlMsg)(
        _In_  UINT id, _In_  UINT uMsg, _In_  WPARAM wParam, _In_  LPARAM lParam, _Out_opt_  LRESULT* pret) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    STDMETHOD(QueryActiveShellView)(
        _Out_ IShellView** ppshv) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        if (ppshv == nullptr)
            return E_POINTER;

        *ppshv = m_pShellView;
        if (m_pShellView == nullptr)
            return E_FAIL;

        m_pShellView->AddRef();
        return S_OK;
    }

    STDMETHOD(OnViewWindowActive)(
        _In_ IShellView* pshv) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        m_pShellView = pshv;
        return S_OK;
    }

    STDMETHOD(SetToolbarItems)(
        _In_ LPTBBUTTONSB lpButtons, _In_  UINT nButtons, _In_  UINT uFlags) override
    {
        TRACE(__FUNCTIONW__ _T(" \n"));
        return E_NOTIMPL;
    }

    // IServiceProvider

    STDMETHOD(QueryService)(
        _In_ REFGUID guidService,
        _In_ REFIID riid,
        _Outptr_ void __RPC_FAR* __RPC_FAR* ppvObject) override
    {
        TRACE(__FUNCTIONW__ _T(" %s %s\n"), StringFromCLSID(guidService).c_str(), StringFromCLSID(riid).c_str());
        return QueryInterface(riid, ppvObject);
    }

private:
    HWND m_hWnd = NULL;
    int m_id = -1;
    CComHeapPtr<ITEMIDLIST_ABSOLUTE> m_pidl;
    IShellView* m_pShellView = nullptr; // Not ref counted to avoid a cycle, cleared when the view is destroyed
};

class CShellFolderViewEvents :
    public CComObjectRootEx<ATL::CComSingleThreadModel>,
    public IDispatchImpl<DShellFolderViewEvents>
{
    BEGIN_COM_MAP(CShellFolderViewEvents)
        COM_INTERFACE_ENTRY(DShellFolderViewEvents)
        COM_INTERFACE_ENTRY(IDispatch)
        COM_INTERFACE_ENTRY(IUnknown)
    END_COM_MAP()

public:
    void Init(HWND hViewWnd)
    {
        m_hViewWnd = hViewWnd;
    }

    // DShellFolderViewEvents

    STDMETHOD(Invoke)(
        _In_  DISPID dispIdMember,
        _In_  REFIID riid,
        _In_  LCID lcid,
        _In_  WORD wFlags,
        _In_  DISPPARAMS* pDispParams,
        _Out_opt_  VARIANT* pVarResult,
        _Out_opt_  EXCEPINFO* pExcepInfo,
        _Out_opt_  UINT* puArgErr) override
    {
        TRACE(__FUNCTIONW__ _T(" %d \n"), dispIdMember);
        switch (dispIdMember)
        {
        case DISPID_VIEWMODECHANGED:
            FixListViewHeader(m_hViewWnd);
            break;
        }
        return S_OK;
        //return IDispatchImpl<DShellFolderViewEvents>::Invoke(dispIdMember, riid, lcid, wFlags, pDispParams, pVarResult, pExcepInfo, puArgErr);
    }

private:
    HWND m_hViewWnd = NULL;
};

void CMiniExplorerWnd::SetId(int id)
{
    m_id = id;
    static_cast<CShellBrowser*>(static_cast<IShellBrowser*>(m_pShellBrowser))->Init(m_hWnd, m_id, m_pidl);
    UpdateFavouriteMenu();
}

void CMiniExplorerWnd::UpdateFavouriteMenu()
{
    CMenuHandle hMenu = GetSystemMenu(FALSE);
    if (hMenu)
        hMenu.CheckMenuItem(SM_FAVOURITE, MF_BYCOMMAND | (GetId() >= 0 ? MF_CHECKED : MF_UNCHECKED));
}

// Find the entry for the folder, creating it if there isn't one so that the id can't be given to another folder
static int FindOrCreate(CRegKey& reg, PCUIDLIST_ABSOLUTE pidl)
{
    bool isnew = false;
    const int id = Find(reg, pidl, isnew);
    if (isnew)
    {
        CRegKey regwnd;
        ATLVERIFY(ERROR_SUCCESS == regwnd.Create(reg, Format(_T("%d"), id).c_str()));
        ATLVERIFY(ERROR_SUCCESS == regwnd.SetBinaryValue(_T("pidl"), reinterpret_cast<const BYTE*>(pidl), ILGetSize(pidl)));
    }
    return id;
}

void CMiniExplorerWnd::MakeFavourite()
{
    CRegKey reg;
    reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));

    CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
    GetPidl(&spidl);

    SetId(FindOrCreate(reg, spidl));
}

void CMiniExplorerWnd::MakeMRU()
{
    CRegKey reg;
    reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\MRU"));

    CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
    GetPidl(&spidl);

    const int id = FindOrCreate(reg, spidl);
    SetId(-id);
    AddMRU(reg, id);
}

int CMiniExplorerWnd::OnCreate(LPCREATESTRUCT lpCreateStruct)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    const MiniExplorerSettings* pSettings = static_cast<MiniExplorerSettings*>(lpCreateStruct->lpCreateParams);

    // The shell's own menus use whatever is set when the view is created
    SetMenuTheme(IsDarkTheme());

    CRect rc;
    GetClientRect(rc);

#ifdef USE_EXPLORER_BROWSER
    ATLVERIFY(SUCCEEDED(SHCoCreateInstance(NULL, &CLSID_ExplorerBrowser, NULL, IID_PPV_ARGS(&m_pExplorerBrowser))));

    ATLVERIFY(SUCCEEDED(m_pExplorerBrowser->SetOptions(EBO_NAVIGATEONCE | EBO_NOBORDER)));
    ATLVERIFY(SUCCEEDED(m_pExplorerBrowser->Initialize(m_hWnd, rc, &fs)));
    ATLVERIFY(SUCCEEDED(m_pExplorerBrowser->BrowseToObject(m_pShellFolder, 0)));

    ATLVERIFY(SUCCEEDED(m_pExplorerBrowser->GetCurrentView(IID_PPV_ARGS(&m_pShellView))));
    //HWND hListView = FindWindowEx(m_hWnd, NULL, WC_LISTVIEW, nullptr);  // Doesn't work as it has a "DirectUIHWND" instead
#else

#if 1
    HRESULT hr = m_pShellFolder->CreateViewObject(m_hWnd, IID_PPV_ARGS(&m_pShellView));
    if (FAILED(hr) || !m_pShellView)
    {
        m_hrCreate = FAILED(hr) ? hr : E_FAIL;
        return -1;
    }
#else
    SFV_CREATE sfvc = {};
    sfvc.cbSize = sizeof(sfvc);
    sfvc.pshf = m_pShellFolder;
    ATLVERIFY(SUCCEEDED(SHCreateShellFolderView(&sfvc, &m_pShellView)));
#endif

    CComObject<CShellBrowser>* pCom;
    ATLVERIFY(SUCCEEDED(CComObject<CShellBrowser>::CreateInstance(&pCom)));
    pCom->Init(m_hWnd, m_id, m_pidl);
    m_pShellBrowser = pCom;

    HWND hViewWnd = NULL;
    CComQIPtr<IShellView3> pShellView3(m_pShellView);
    if (pShellView3)
    {
        hr = pShellView3->CreateViewWindow3(m_pShellBrowser, nullptr, SV3CVW3_FORCEFOLDERFLAGS | SV3CVW3_FORCEVIEWMODE, static_cast<FOLDERFLAGS>(-1), pSettings->flags, pSettings->ViewMode, nullptr, rc, &hViewWnd);
    }
    // else TODO Implement IShellView2
    else
    {
        FOLDERSETTINGS fs = {};
        fs.ViewMode = pSettings->ViewMode;
        fs.fFlags = pSettings->flags;  // https://docs.microsoft.com/en-gb/windows/win32/api/shobjidl_core/ne-shobjidl_core-folderflags
        hr = m_pShellView->CreateViewWindow(nullptr, &fs, m_pShellBrowser, rc, &hViewWnd);
    }
    if (FAILED(hr) || hViewWnd == NULL)
    {
        m_pShellBrowser->OnViewWindowActive(nullptr);
        m_hrCreate = FAILED(hr) ? hr : E_FAIL;
        return -1;
    }
    m_hViewWnd = hViewWnd;

    //CComQIPtr<IFolderView> pFolderView(m_pShellView);
    CComQIPtr<IFolderView2> pFolderView2(m_pShellView);

    if (pFolderView2)
    {
        //ATLVERIFY(SUCCEEDED(pFolderView2->SetCurrentFolderFlags(static_cast<FOLDERFLAGS>(-1), pSettings->flags)));
        if (pSettings->iIconSize > 0)
            ATLVERIFY(SUCCEEDED(pFolderView2->SetViewModeAndIconSize(pSettings->ViewMode, pSettings->iIconSize)));
        // TODO Set sort columns
    }
#if 0
    else if (pFolderView)
    {
        //ATLVERIFY(SUCCEEDED(pFolderView->SetCurrentViewMode(pSettings->ViewMode)));
    }
#endif

    ATLVERIFY(SUCCEEDED(m_pShellView->UIActivate(SVUIA_ACTIVATE_NOFOCUS)));

#endif

    ApplyTheme();

    CComQIPtr<IDropTarget> pDropTarget(m_pShellView);
    ATLVERIFY(pDropTarget);
    ATLVERIFY(SUCCEEDED(RegisterDragDrop(m_hWnd, pDropTarget)));

    CComPtr<IDispatch> viewDisp;
    ATLVERIFY(SUCCEEDED(m_pShellView->GetItemObject(SVGIO_BACKGROUND, IID_PPV_ARGS(&viewDisp))));

    CComObject<CShellFolderViewEvents>* pEvents;
    ATLVERIFY(SUCCEEDED(CComObject<CShellFolderViewEvents>::CreateInstance(&pEvents)));
    pEvents->Init(m_hViewWnd);
    m_pEvents = pEvents;

    ATLVERIFY(SUCCEEDED(AtlAdvise(viewDisp, m_pEvents, __uuidof(DShellFolderViewEvents), &m_dwCookie)));

    CMenuHandle hMenu = GetSystemMenu(FALSE);
    if (hMenu)
    {
        // TODO Shell_MergeMenus(hMenu, hMenuMerge, )
        hMenu.AppendMenu(MF_SEPARATOR);
        hMenu.AppendMenu(MF_STRING, SM_FAVOURITE, _T("Favourite"));
        hMenu.AppendMenu(MF_STRING, SM_HIDE_SHORTCUT_ARROWS, _T("Hide shortcut arrows"));
        hMenu.AppendMenu(MF_STRING, SM_OPEN_IN_EXPLORER, _T("Open in Explorer..."));
        hMenu.AppendMenu(MF_STRING, SM_OPEN_UP, _T("Up..."));

        UpdateFavouriteMenu();
    }

    SetHideShortcutArrows(pSettings->bHideShortcutArrows);

    m_hrCreate = S_OK;
    return 0;
}

void CMiniExplorerWnd::SetHideShortcutArrows(bool bHide)
{
    m_bHideShortcutArrows = bHide;
    SetWindowSubclass(m_hViewWnd, ViewSubclassProc, 0, m_bHideShortcutArrows);  // Only updates the data if already subclassed
    m_hViewWnd.RedrawWindow(nullptr, NULL, RDW_INVALIDATE | RDW_ERASE | RDW_ALLCHILDREN);

    CMenuHandle hMenu = GetSystemMenu(FALSE);
    if (hMenu)
        hMenu.CheckMenuItem(SM_HIDE_SHORTCUT_ARROWS, MF_BYCOMMAND | (m_bHideShortcutArrows ? MF_CHECKED : MF_UNCHECKED));
}

void CMiniExplorerWnd::ApplyTheme()
{
    m_bDark = IsDarkTheme();

    const BOOL bDarkCaption = m_bDark;
    DwmSetWindowAttribute(m_hWnd, DWMWA_USE_IMMERSIVE_DARK_MODE, &bDarkCaption, sizeof(bDarkCaption));  // Fails on older versions of Windows
    SetMenuTheme(m_bDark);

    // Black is drawn as transparent when blurred, so dark text would be unreadable
    SetWindowBlur(*this, m_bDark);

    // The system colours don't change with the dark theme, but do with high contrast themes
    const COLORREF clrText = m_bDark ? RGB(250, 250, 250) : GetSysColor(COLOR_WINDOWTEXT);
    const COLORREF clrBackground = m_bDark ? RGB(0, 0, 0) : GetSysColor(COLOR_WINDOW);

    CComQIPtr<IVisualProperties> pVisualProperties(m_pShellView);
    if (pVisualProperties)
    {
        const COLORREF clrSortColumn = m_bDark ? RGB(25, 25, 25) : IsHighContrast() ? clrBackground : RGB(245, 245, 245);
        const COLORREF clrSubText = m_bDark ? RGB(100, 100, 100) : GetSysColor(COLOR_GRAYTEXT);
        ATLVERIFY(SUCCEEDED(pVisualProperties->SetColor(VPCF_TEXT, clrText)));
        ATLVERIFY(SUCCEEDED(pVisualProperties->SetColor(VPCF_BACKGROUND, clrBackground)));
        ATLVERIFY(SUCCEEDED(pVisualProperties->SetColor(VPCF_SORTCOLUMN, clrSortColumn)));
        ATLVERIFY(SUCCEEDED(pVisualProperties->SetColor(VPCF_SUBTEXT, clrSubText)));
        ATLVERIFY(SUCCEEDED(pVisualProperties->SetColor(VPCF_TEXTBACKGROUND, clrBackground)));
    }
    else
    {
        HWND hListView = FindWindowEx(m_hViewWnd, NULL, WC_LISTVIEW, nullptr);
        if (hListView != NULL)
        {
            ListView_SetBkColor(hListView, clrBackground);
            ListView_SetTextColor(hListView, clrText);
            ListView_SetTextBkColor(hListView, m_bDark ? RGB(61, 61, 61) : clrBackground);
        }
    }

    FixListViewHeader(m_hViewWnd);

    RedrawWindow(nullptr, NULL, RDW_INVALIDATE | RDW_ERASE | RDW_FRAME | RDW_ALLCHILDREN);
}

void CMiniExplorerWnd::SaveSettings()
{
    const std::wstring keyname = m_id >= 0
        ? Format(_T("Software\\RadSoft\\MiniExplorer\\Windows\\%d"), m_id)
        : Format(_T("Software\\RadSoft\\MiniExplorer\\MRU\\%d"), -m_id);

    CRegKey reg;
    ATLVERIFY(ERROR_SUCCESS == reg.Create(HKEY_CURRENT_USER, keyname.c_str()));

    if (m_pidl != nullptr)
        ATLVERIFY(ERROR_SUCCESS == reg.SetBinaryValue(_T("pidl"), reinterpret_cast<BYTE*>(static_cast<PIDLIST_ABSOLUTE>(m_pidl)), ILGetSize(m_pidl)));

    CRect rc;
    GetWindowRect(rc);
    if (IsIconic() || IsZoomed())
    {
        // Save the restored position, which is relative to the work area
        WINDOWPLACEMENT wp = {};
        wp.length = sizeof(wp);
        MONITORINFO mi = {};
        mi.cbSize = sizeof(mi);
        if (GetWindowPlacement(&wp) && GetMonitorInfo(MonitorFromWindow(m_hWnd, MONITOR_DEFAULTTONEAREST), &mi))
        {
            rc = wp.rcNormalPosition;
            rc.OffsetRect(mi.rcWork.left - mi.rcMonitor.left, mi.rcWork.top - mi.rcMonitor.top);
        }
    }
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("top"), rc.top));
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("left"), rc.left));
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("bottom"), rc.bottom));
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("right"), rc.right));

    m_pShellView->SaveViewState();

    const MiniExplorerSettings settings = GetSettings(m_pShellView);

    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("view"), settings.ViewMode));
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("flags"), settings.flags));
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("iconsize"), settings.iIconSize));
    ATLVERIFY(ERROR_SUCCESS == reg.SetDWORDValue(_T("hidearrows"), m_bHideShortcutArrows));
}

void CMiniExplorerWnd::OnEndSession(BOOL bEnding, UINT uLogOff)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    // Windows ends the process without destroying the window
    if (bEnding && SUCCEEDED(m_hrCreate))
        SaveSettings();
}

void CMiniExplorerWnd::OnDestroy()
{
    TRACE(__FUNCTIONW__ _T(" \n"));

    // OnCreate failed so there is no view, and the saved settings should be left alone
    if (FAILED(m_hrCreate))
        return;

    ATLVERIFY(SUCCEEDED(RevokeDragDrop(m_hWnd)));

    CComPtr<IDispatch> viewDisp;
    ATLVERIFY(SUCCEEDED(m_pShellView->GetItemObject(SVGIO_BACKGROUND, IID_PPV_ARGS(&viewDisp))));

    ATLVERIFY(SUCCEEDED(AtlUnadvise(viewDisp, __uuidof(DShellFolderViewEvents), m_dwCookie)));

    SaveSettings();

#ifdef USE_EXPLORER_BROWSER
    ATLVERIFY(SUCCEEDED(m_pExplorerBrowser->Destroy()));
#else
    ATLVERIFY(SUCCEEDED(m_pShellView->UIActivate(SVUIA_DEACTIVATE)));
    ATLVERIFY(SUCCEEDED(m_pShellView->DestroyViewWindow()));
    m_pShellBrowser->OnViewWindowActive(nullptr);
#endif
}

void CMiniExplorerWnd::OnSize(UINT nType, CSize size)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    CRect rc(0, 0, size.cx, size.cy);
#ifdef USE_EXPLORER_BROWSER
    m_pExplorerBrowser->SetRect(NULL, rc);
#else
    if (m_hViewWnd)
        m_hViewWnd.SetWindowPos(NULL, rc.left, rc.top, rc.Width(), rc.Height(), SWP_NOZORDER);
#endif
}

void CMiniExplorerWnd::OnEnterSizeMove()
{
    SetWindowBlur(*this, false);
}

void CMiniExplorerWnd::OnExitSizeMove()
{
    SetWindowBlur(*this, m_bDark);
}

void CMiniExplorerWnd::OnSetFocus(CWindow wndOld)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    m_pShellView->UIActivate(SVUIA_ACTIVATE_FOCUS);
    //m_hViewWnd.SetFocus();
}

void CMiniExplorerWnd::OnDpiChanged(UINT nDpiX, UINT nDpiY, PRECT pRect)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    SetWindowPos(NULL, pRect, SWP_NOZORDER | SWP_NOACTIVATE);
}

void CMiniExplorerWnd::OnSettingChange(UINT uFlags, LPCTSTR lpszSection)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    if (uFlags == SPI_SETHIGHCONTRAST || (lpszSection != nullptr && _tcscmp(lpszSection, _T("ImmersiveColorSet")) == 0))
        ApplyTheme();
    SetMsgHandled(FALSE);
}

void CMiniExplorerWnd::OnSysCommand(UINT nID, CPoint point)
{
    TRACE(__FUNCTIONW__ _T(" \n"));
    switch (nID)
    {
    case SM_FAVOURITE:
        if (GetId() >= 0)
        {
            // TODO Remove from favourites
            {
                CRegKey reg;
                reg.Create(HKEY_CURRENT_USER, _T("Software\\RadSoft\\MiniExplorer\\Windows"));
                reg.DeleteSubKey(Format(_T("%d"), m_id).c_str());
            }

            MakeMRU();
        }
        else
        {
            // Process any favourites removed from the jump list first, otherwise adding one of them again would be undone
            CreateJumpList();
            MakeFavourite();
        }

        CreateJumpList();
        break;

    case SM_HIDE_SHORTCUT_ARROWS:
        SetHideShortcutArrows(!m_bHideShortcutArrows);
        break;

    case SM_OPEN_IN_EXPLORER:
        {
            CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
            GetPidl(&spidl);

#if 0
            CComHeapPtr<WCHAR> name;
            ATLVERIFY(SUCCEEDED(SHGetNameFromIDList(spidl, SIGDN_FILESYSPATH, &name)));

            // %SystemRoot%\Explorer.exe /e,::{MyExtension CLSID},objectname

            STARTUPINFO startup_info = {};
            startup_info.cb = sizeof(STARTUPINFO);
            PROCESS_INFORMATION process_info = {};

            WCHAR cmd[1024];
            //wsprintf(cmd, L"%SystemRoot%\Explorer.exe /e,::{MyExtension CLSID},objectname", );
            wsprintf(cmd, L"Explorer.exe \"%s\"", static_cast<const OLECHAR*>(name));

            BOOL rv = ::CreateProcess(
                NULL,                // LPCTSTR lpApplicationName
                cmd,                 // LPTSTR lpCommandLine
                NULL,                // LPSECURITY_ATTRIBUTES lpProcessAttributes
                NULL,                // LPSECURITY_ATTRIBUTES lpThreadAttributes
                FALSE,               // BOOL bInheritHandles
                0,                   // DWORD dwCreationFlags
                NULL,                // LPVOID lpEnvironment
                NULL,                // LPCTSTR lpCurrentDirectory
                &startup_info,       // LPSTARTUPINFO lpStartupInfo
                &process_info        // LPPROCESS_INFORMATION lpProcessInformation
            );

            if (rv)
            {
                ::CloseHandle(process_info.hThread);
                ::CloseHandle(process_info.hProcess);
            }
            else
            {
            }
#else
            CComPtr<IWebBrowser2> pwb;
            if (FAILED(pwb.CoCreateInstance(CLSID_ShellBrowserWindow, nullptr, CLSCTX_LOCAL_SERVER)))
            {
                MessageBox(_T("Unable to open Explorer."), GetWndCaption(), MB_ICONERROR | MB_OK);
                break;
            }

            ATLVERIFY(SUCCEEDED(CoAllowSetForegroundWindow(pwb, 0)));

            CComVariant varTarget;
            ATLVERIFY(SUCCEEDED(InitVariantFromBuffer(spidl, ILGetSize(spidl), &varTarget)));

            CComVariant vEmpty;
            ATLVERIFY(SUCCEEDED(pwb->Navigate2(&varTarget, &vEmpty, &vEmpty, &vEmpty, &vEmpty)));
            ATLVERIFY(SUCCEEDED(pwb->put_Visible(VARIANT_TRUE)));
#endif
        }
        break;

    case SM_OPEN_UP:
        {
            CComHeapPtr<ITEMIDLIST_ABSOLUTE> spidl;
            GetPidl(&spidl);

            if (ILRemoveLastID(spidl))
            {
                const MiniExplorerSettings settings = GetSettings(m_pShellView);
                if (!OpenFavourite(spidl))
                    OpenMRU(spidl, settings);
            }
        }
        break;

    default:
        SetMsgHandled(FALSE);
        break;
    }
}
