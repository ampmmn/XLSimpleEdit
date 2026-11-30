#include "framework.h"
#include "XLSimpleEdit.h"

#include <oleauto.h>
#include <string>
#include <vector>

namespace
{
    constexpr wchar_t WindowClassName[] = L"XLSimpleEditWindow";
    constexpr int EditControlId = 1001;

    enum class EditorResult
    {
        Accepted,
        Canceled,
        Failed
    };

    struct EditorState
    {
        HWND owner = nullptr;
        HWND window = nullptr;
        HWND edit = nullptr;
        IDispatch* excel = nullptr;
        IDispatch* workbook = nullptr;
        IDispatch* worksheet = nullptr;
        IDispatch* cell = nullptr;
        std::wstring workbookFullName;
        std::wstring worksheetCodeName;
        std::wstring worksheetName;
        std::wstring cellAddress;
        VARIANT originalFormula{};
        std::wstring editedFormula;
        bool accepted = false;
    };

    HRESULT GetDispatchProperty(IDispatch* object, LPCOLESTR name, IDispatch** value)
    {
        if (object == nullptr || value == nullptr)
        {
            return E_POINTER;
        }

        *value = nullptr;
        LPOLESTR memberName = const_cast<LPOLESTR>(name);
        DISPID memberId = DISPID_UNKNOWN;
        HRESULT result = object->GetIDsOfNames(IID_NULL, &memberName, 1, LOCALE_USER_DEFAULT, &memberId);
        if (FAILED(result))
        {
            return result;
        }

        DISPPARAMS parameters{};
        VARIANT valueVariant;
        VariantInit(&valueVariant);
        result = object->Invoke(memberId, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &parameters, &valueVariant, nullptr, nullptr);
        if (SUCCEEDED(result))
        {
            result = VariantChangeType(&valueVariant, &valueVariant, 0, VT_DISPATCH);
            if (SUCCEEDED(result))
            {
                *value = valueVariant.pdispVal;
                valueVariant.vt = VT_EMPTY;
            }
        }

        VariantClear(&valueVariant);
        return result;
    }

    HRESULT GetVariantProperty(IDispatch* object, LPCOLESTR name, VARIANT* value)
    {
        if (object == nullptr || value == nullptr)
        {
            return E_POINTER;
        }

        LPOLESTR memberName = const_cast<LPOLESTR>(name);
        DISPID memberId = DISPID_UNKNOWN;
        HRESULT result = object->GetIDsOfNames(IID_NULL, &memberName, 1, LOCALE_USER_DEFAULT, &memberId);
        if (FAILED(result))
        {
            return result;
        }

        DISPPARAMS parameters{};
        VariantInit(value);
        return object->Invoke(memberId, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYGET, &parameters, value, nullptr, nullptr);
    }

    HRESULT GetStringProperty(IDispatch* object, LPCOLESTR name, std::wstring* value)
    {
        if (value == nullptr)
        {
            return E_POINTER;
        }

        VARIANT propertyValue;
        VARIANT stringValue;
        VariantInit(&propertyValue);
        VariantInit(&stringValue);
        HRESULT result = GetVariantProperty(object, name, &propertyValue);
        if (SUCCEEDED(result))
        {
            result = VariantChangeType(&stringValue, &propertyValue, 0, VT_BSTR);
        }
        if (SUCCEEDED(result))
        {
            *value = stringValue.bstrVal == nullptr ? L"" : stringValue.bstrVal;
        }

        VariantClear(&stringValue);
        VariantClear(&propertyValue);
        return result;
    }

    HRESULT SetVariantProperty(IDispatch* object, LPCOLESTR name, const VARIANT* value)
    {
        if (object == nullptr || value == nullptr)
        {
            return E_POINTER;
        }

        LPOLESTR memberName = const_cast<LPOLESTR>(name);
        DISPID memberId = DISPID_UNKNOWN;
        HRESULT result = object->GetIDsOfNames(IID_NULL, &memberName, 1, LOCALE_USER_DEFAULT, &memberId);
        if (FAILED(result))
        {
            return result;
        }

        VARIANT argument;
        VariantInit(&argument);
        result = VariantCopy(&argument, value);
        if (FAILED(result))
        {
            return result;
        }

        DISPID propertyPutId = DISPID_PROPERTYPUT;
        DISPPARAMS parameters{};
        parameters.rgvarg = &argument;
        parameters.rgdispidNamedArgs = &propertyPutId;
        parameters.cArgs = 1;
        parameters.cNamedArgs = 1;
        result = object->Invoke(memberId, IID_NULL, LOCALE_USER_DEFAULT, DISPATCH_PROPERTYPUT, &parameters, nullptr, nullptr, nullptr);
        VariantClear(&argument);
        return result;
    }

    HRESULT GetExcelApplication(IDispatch** application)
    {
        if (application == nullptr)
        {
            return E_POINTER;
        }

        *application = nullptr;
        CLSID excelClassId{};
        HRESULT result = CLSIDFromProgID(L"Excel.Application", &excelClassId);
        if (FAILED(result))
        {
            return result;
        }

        IUnknown* runningObject = nullptr;
        result = GetActiveObject(excelClassId, nullptr, &runningObject);
        if (FAILED(result))
        {
            return result;
        }

        result = runningObject->QueryInterface(IID_IDispatch, reinterpret_cast<void**>(application));
        runningObject->Release();
        return result;
    }

    HRESULT GetExcelWindowHandle(IDispatch* application, HWND* window)
    {
        if (window == nullptr)
        {
            return E_POINTER;
        }

        *window = nullptr;
        VARIANT handleValue;
        HRESULT result = GetVariantProperty(application, L"Hwnd", &handleValue);
        if (FAILED(result))
        {
            return result;
        }

        VARIANT handleAsInt64;
        VariantInit(&handleAsInt64);
        result = VariantChangeType(&handleAsInt64, &handleValue, 0, VT_I8);
        VariantClear(&handleValue);
        if (FAILED(result))
        {
            return result;
        }

        HWND excelWindow = reinterpret_cast<HWND>(static_cast<INT_PTR>(handleAsInt64.llVal));
        VariantClear(&handleAsInt64);
        if (!IsWindow(excelWindow))
        {
            return E_INVALIDARG;
        }

        *window = excelWindow;
        return S_OK;
    }

    bool SameFormula(const VARIANT& left, const VARIANT& right)
    {
        if (left.vt != right.vt)
        {
            return false;
        }

        if (left.vt == VT_BSTR)
        {
            const wchar_t* leftText = left.bstrVal == nullptr ? L"" : left.bstrVal;
            const wchar_t* rightText = right.bstrVal == nullptr ? L"" : right.bstrVal;
            return wcscmp(leftText, rightText) == 0;
        }

        if (left.vt == VT_EMPTY || left.vt == VT_NULL)
        {
            return true;
        }

        return VarCmp(const_cast<VARIANT*>(&left), const_cast<VARIANT*>(&right), LOCALE_USER_DEFAULT, 0) == VARCMP_EQ;
    }

    std::wstring FormulaToText(const VARIANT& formula)
    {
        VARIANT text;
        VariantInit(&text);
        if (SUCCEEDED(VariantChangeType(&text, const_cast<VARIANT*>(&formula), 0, VT_BSTR)))
        {
            const std::wstring result = text.bstrVal == nullptr ? L"" : text.bstrVal;
            VariantClear(&text);
            return result;
        }

        VariantClear(&text);
        return L"";
    }

    void ShowError(HWND owner, const wchar_t* message)
    {
        MessageBoxW(owner, message, L"XLSimpleEdit", MB_OK | MB_ICONERROR);
    }

    void ReleaseState(EditorState& state)
    {
        VariantClear(&state.originalFormula);
        if (state.cell != nullptr)
        {
            state.cell->Release();
        }
        if (state.worksheet != nullptr)
        {
            state.worksheet->Release();
        }
        if (state.workbook != nullptr)
        {
            state.workbook->Release();
        }
        if (state.excel != nullptr)
        {
            state.excel->Release();
        }
    }

    void FinishDialog(EditorState* state, bool accepted)
    {
        if (state == nullptr || state->window == nullptr)
        {
            return;
        }

        state->accepted = accepted;
        if (accepted)
        {
            const int length = GetWindowTextLengthW(state->edit);
            std::vector<wchar_t> text(static_cast<size_t>(length) + 1);
            GetWindowTextW(state->edit, text.data(), length + 1);
            state->editedFormula.assign(text.data());
        }

        HWND window = state->window;
        state->window = nullptr;
        DestroyWindow(window);
    }

    void LayoutControls(HWND window, EditorState* state)
    {
        RECT client{};
        GetClientRect(window, &client);
        const int width = client.right - client.left;
        const int height = client.bottom - client.top;
        const int margin = 12;
        MoveWindow(state->edit, margin, margin, width - margin * 2, height - margin * 2, TRUE);
    }

    LRESULT CALLBACK EditorWindowProc(HWND window, UINT message, WPARAM wParam, LPARAM lParam)
    {
        EditorState* state = reinterpret_cast<EditorState*>(GetWindowLongPtrW(window, GWLP_USERDATA));
        if (message == WM_NCCREATE)
        {
            const auto create = reinterpret_cast<CREATESTRUCTW*>(lParam);
            state = static_cast<EditorState*>(create->lpCreateParams);
            SetWindowLongPtrW(window, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(state));
            state->window = window;
        }

        switch (message)
        {
        case WM_CREATE:
        {
            state->edit = CreateWindowExW(
                WS_EX_CLIENTEDGE,
                L"RICHEDIT50W",
                L"",
                WS_CHILD | WS_VISIBLE | WS_TABSTOP | WS_VSCROLL | ES_MULTILINE | ES_AUTOVSCROLL | ES_WANTRETURN,
                0, 0, 0, 0,
                window,
                reinterpret_cast<HMENU>(static_cast<INT_PTR>(EditControlId)),
                GetModuleHandleW(nullptr),
                nullptr);
            if (state->edit == nullptr)
            {
                return -1;
            }

            const HFONT font = static_cast<HFONT>(GetStockObject(DEFAULT_GUI_FONT));
            SendMessageW(state->edit, WM_SETFONT, reinterpret_cast<WPARAM>(font), TRUE);
            SetWindowTextW(state->edit, FormulaToText(state->originalFormula).c_str());
            const int textLength = GetWindowTextLengthW(state->edit);
            SendMessageW(state->edit, EM_SETSEL, static_cast<WPARAM>(textLength), static_cast<LPARAM>(textLength));
            LayoutControls(window, state);
            SetFocus(state->edit);
            return 0;
        }
        case WM_SIZE:
            if (state != nullptr && state->edit != nullptr)
            {
                LayoutControls(window, state);
            }
            return 0;
        case WM_CLOSE:
            FinishDialog(state, false);
            return 0;
        case WM_NCDESTROY:
            if (state != nullptr && state->window == window)
            {
                state->window = nullptr;
            }
            SetWindowLongPtrW(window, GWLP_USERDATA, 0);
            break;
        }

        return DefWindowProcW(window, message, wParam, lParam);
    }

    bool RegisterEditorWindowClass(HINSTANCE instance)
    {
        WNDCLASSEXW windowClass{};
        windowClass.cbSize = sizeof(windowClass);
        windowClass.lpfnWndProc = EditorWindowProc;
        windowClass.hInstance = instance;
        windowClass.hCursor = LoadCursorW(nullptr, IDC_IBEAM);
        windowClass.hbrBackground = reinterpret_cast<HBRUSH>(COLOR_WINDOW + 1);
        windowClass.lpszClassName = WindowClassName;
        return RegisterClassExW(&windowClass) != 0 || GetLastError() == ERROR_CLASS_ALREADY_EXISTS;
    }

    EditorResult ShowEditor(EditorState& state)
    {
        HMODULE richEdit = LoadLibraryW(L"Msftedit.dll");
        if (richEdit == nullptr)
        {
            ShowError(state.owner, L"RichEditコントロールを読み込めませんでした。");
            return EditorResult::Failed;
        }

        HINSTANCE instance = GetModuleHandleW(nullptr);
        if (!RegisterEditorWindowClass(instance))
        {
            FreeLibrary(richEdit);
            ShowError(state.owner, L"編集ウィンドウを初期化できませんでした。");
            return EditorResult::Failed;
        }

        RECT ownerRect{};
        GetWindowRect(state.owner, &ownerRect);
        const int width = 560;
        const int height = 350;
        const int x = ownerRect.left + ((ownerRect.right - ownerRect.left) - width) / 2;
        const int y = ownerRect.top + ((ownerRect.bottom - ownerRect.top) - height) / 2;
        state.window = CreateWindowExW(
            WS_EX_DLGMODALFRAME,
            WindowClassName,
            L"セルのテキスト編集",
            WS_CAPTION | WS_SYSMENU | WS_THICKFRAME | WS_POPUP,
            x, y, width, height,
            state.owner,
            nullptr,
            instance,
            &state);
        if (state.window == nullptr)
        {
            FreeLibrary(richEdit);
            ShowError(state.owner, L"編集ウィンドウを作成できませんでした。");
            return EditorResult::Failed;
        }

        ShowWindow(state.window, SW_SHOWNORMAL);
        UpdateWindow(state.window);
        SetForegroundWindow(state.window);
        SetFocus(state.edit);

        MSG message{};
        while (IsWindow(state.window) && GetMessageW(&message, nullptr, 0, 0) > 0)
        {
            if (message.message == WM_KEYDOWN)
            {
                if (message.wParam == VK_ESCAPE)
                {
                    FinishDialog(&state, false);
                    continue;
                }
                if (message.wParam == VK_RETURN && GetFocus() == state.edit && (GetKeyState(VK_CONTROL) & 0x8000) != 0)
                {
                    FinishDialog(&state, true);
                    continue;
                }
            }

            TranslateMessage(&message);
            DispatchMessageW(&message);
        }

        FreeLibrary(richEdit);
        return state.accepted ? EditorResult::Accepted : EditorResult::Canceled;
    }

    bool LoadInitialCell(EditorState& state)
    {
        if (FAILED(GetDispatchProperty(state.excel, L"ActiveWorkbook", &state.workbook)) || state.workbook == nullptr)
        {
            ShowError(state.owner, L"アクティブなブックを取得できませんでした。");
            return false;
        }
        if (FAILED(GetDispatchProperty(state.excel, L"ActiveSheet", &state.worksheet)) || state.worksheet == nullptr)
        {
            ShowError(state.owner, L"アクティブなシートを取得できませんでした。");
            return false;
        }
        if (FAILED(GetDispatchProperty(state.excel, L"ActiveCell", &state.cell)) || state.cell == nullptr)
        {
            ShowError(state.owner, L"アクティブセルを取得できませんでした。");
            return false;
        }
        if (FAILED(GetStringProperty(state.workbook, L"FullName", &state.workbookFullName)) ||
            FAILED(GetStringProperty(state.worksheet, L"CodeName", &state.worksheetCodeName)) ||
            FAILED(GetStringProperty(state.worksheet, L"Name", &state.worksheetName)) ||
            FAILED(GetStringProperty(state.cell, L"Address", &state.cellAddress)))
        {
            ShowError(state.owner, L"ブック、シート、セルの識別情報を取得できませんでした。");
            return false;
        }
        if (FAILED(GetVariantProperty(state.cell, L"Formula", &state.originalFormula)))
        {
            ShowError(state.owner, L"セルの数式または値を取得できませんでした。");
            return false;
        }
        return true;
    }

    bool ValidateAndWriteFormula(EditorState& state)
    {
        IDispatch* activeWorkbook = nullptr;
        IDispatch* activeSheet = nullptr;
        IDispatch* activeCell = nullptr;
        VARIANT currentFormula;
        VariantInit(&currentFormula);

        std::wstring activeWorkbookFullName;
        std::wstring activeWorksheetCodeName;
        std::wstring activeWorksheetName;
        std::wstring activeCellAddress;

        bool valid = SUCCEEDED(GetDispatchProperty(state.excel, L"ActiveWorkbook", &activeWorkbook)) &&
            SUCCEEDED(GetDispatchProperty(state.excel, L"ActiveSheet", &activeSheet)) &&
            SUCCEEDED(GetDispatchProperty(state.excel, L"ActiveCell", &activeCell)) &&
            activeWorkbook != nullptr && activeSheet != nullptr && activeCell != nullptr;
        if (valid)
        {
            valid = SUCCEEDED(GetStringProperty(activeWorkbook, L"FullName", &activeWorkbookFullName)) &&
                SUCCEEDED(GetStringProperty(activeSheet, L"CodeName", &activeWorksheetCodeName)) &&
                SUCCEEDED(GetStringProperty(activeSheet, L"Name", &activeWorksheetName)) &&
                SUCCEEDED(GetStringProperty(activeCell, L"Address", &activeCellAddress)) &&
                activeWorkbookFullName == state.workbookFullName &&
                activeWorksheetCodeName == state.worksheetCodeName &&
                activeWorksheetName == state.worksheetName &&
                activeCellAddress == state.cellAddress &&
                SUCCEEDED(GetVariantProperty(state.cell, L"Formula", &currentFormula)) &&
                SameFormula(state.originalFormula, currentFormula);
        }

        if (!valid)
        {
            ShowError(state.owner, L"編集中にブック、シート、セル、またはセルの内容が変化したため、書き戻しませんでした。");
        }
        else
        {
            VARIANT editedFormula;
            VariantInit(&editedFormula);
            editedFormula.vt = VT_BSTR;
            editedFormula.bstrVal = SysAllocString(state.editedFormula.c_str());
            if (editedFormula.bstrVal == nullptr)
            {
                ShowError(state.owner, L"編集内容を確保できませんでした。");
                valid = false;
            }
            else if (FAILED(SetVariantProperty(state.cell, L"Formula", &editedFormula)))
            {
                ShowError(state.owner, L"編集内容をExcelのセルに書き戻せませんでした。");
                valid = false;
            }
            VariantClear(&editedFormula);
        }

        VariantClear(&currentFormula);
        if (activeCell != nullptr)
        {
            activeCell->Release();
        }
        if (activeSheet != nullptr)
        {
            activeSheet->Release();
        }
        if (activeWorkbook != nullptr)
        {
            activeWorkbook->Release();
        }
        return valid;
    }
}

int APIENTRY wWinMain(_In_ HINSTANCE instance, _In_opt_ HINSTANCE previousInstance, _In_ LPWSTR commandLine, _In_ int showCommand)
{
    UNREFERENCED_PARAMETER(previousInstance);
    UNREFERENCED_PARAMETER(commandLine);
    UNREFERENCED_PARAMETER(showCommand);

    const HRESULT comResult = CoInitializeEx(nullptr, COINIT_APARTMENTTHREADED);
    if (FAILED(comResult))
    {
        ShowError(nullptr, L"COMを初期化できませんでした。");
        return 1;
    }

    EditorState state;
    if (FAILED(GetExcelApplication(&state.excel)) || state.excel == nullptr)
    {
        ShowError(nullptr, L"起動中のExcelインスタンスにCOM接続できません。");
        CoUninitialize();
        return 1;
    }

    if (FAILED(GetExcelWindowHandle(state.excel, &state.owner)) || state.owner == nullptr)
    {
        ShowError(nullptr, L"接続したExcelのウィンドウハンドルを取得できませんでした。");
        ReleaseState(state);
        CoUninitialize();
        return 1;
    }

    bool succeeded = LoadInitialCell(state);
    if (succeeded)
    {
        const EditorResult editorResult = ShowEditor(state);
        if (editorResult == EditorResult::Accepted)
        {
            succeeded = ValidateAndWriteFormula(state);
        }
        else if (editorResult == EditorResult::Failed)
        {
            succeeded = false;
        }
    }

    ReleaseState(state);
    CoUninitialize();
    return succeeded ? 0 : 1;
}
