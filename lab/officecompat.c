#define WINUSERAPI
#define WINBASEAPI
#include <windows.h>

__declspec(dllexport) BOOL WINAPI CalculatePopupWindowPosition(const POINT *anchor, const SIZE *size,
        UINT flags, RECT *exclude, RECT *position)
{
    MONITORINFO info = { .cbSize = sizeof(info) };
    LONG x, y;

    if (!anchor || !size || !position || size->cx < 0 || size->cy < 0)
    {
        SetLastError(ERROR_INVALID_PARAMETER);
        return FALSE;
    }
    if (!GetMonitorInfoW(MonitorFromPoint(*anchor, MONITOR_DEFAULTTONEAREST), &info))
        return FALSE;

    x = anchor->x;
    y = anchor->y;
    if (flags & TPM_CENTERALIGN) x -= size->cx / 2;
    else if (flags & TPM_RIGHTALIGN) x -= size->cx;
    if (flags & TPM_VCENTERALIGN) y -= size->cy / 2;
    else if (flags & TPM_BOTTOMALIGN) y -= size->cy;

    if (exclude && y + size->cy > info.rcWork.bottom && exclude->top - size->cy >= info.rcWork.top)
        y = exclude->top - size->cy;

    x = max(info.rcWork.left, min(x, info.rcWork.right - size->cx));
    y = max(info.rcWork.top, min(y, info.rcWork.bottom - size->cy));
    return SetRect(position, x, y, x + size->cx, y + size->cy);
}

__declspec(dllexport) BOOL WINAPI InheritWindowMonitor(HWND window, HWND source)
{
    if (IsWindow(window) && IsWindow(source) &&
        MonitorFromWindow(window, MONITOR_DEFAULTTONEAREST) == MonitorFromWindow(source, MONITOR_DEFAULTTONEAREST))
        return TRUE;
    SetLastError(ERROR_NOT_SUPPORTED);
    return FALSE;
}

__declspec(dllexport) BOOL WINAPI SetFileShortNameW(HANDLE file, const WCHAR *name)
{
    (void)file;
    (void)name;
    SetLastError(ERROR_NOT_SUPPORTED);
    return FALSE;
}

__declspec(dllexport) BOOL WINAPI SetFileShortNameA(HANDLE file, const char *name)
{
    (void)file;
    (void)name;
    SetLastError(ERROR_NOT_SUPPORTED);
    return FALSE;
}

__declspec(dllexport) LONG WINAPI FindPackagesByPackageFamily(const WCHAR *family, UINT32 flags, UINT32 *count,
        WCHAR **names, UINT32 *size, WCHAR *buffer, UINT32 *properties)
{
    (void)flags;
    (void)names;
    (void)buffer;
    (void)properties;
    if (!family || !count || !size)
        return ERROR_INVALID_PARAMETER;
    *count = 0;
    *size = 0;
    return ERROR_SUCCESS;
}
