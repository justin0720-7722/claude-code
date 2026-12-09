Attribute VB_Name = "modBuildUI"
Option Compare Database
Option Explicit

'==================================================================
'  HW4 設計使用者操作介面 ── 表單自動產生器 (modBuildUI)
'
'  用法：
'    1. 在你的資料庫按 Alt+F11 開啟 VBA 編輯器
'    2. 檔案 → 匯入檔案 → 選 modBuildUI.bas
'    3. 把游標放在下方 BuildUI 程序裡，按 F5 執行
'    4. 輸入要做介面的「資料表名稱」與「畫面上顯示的中文名稱」
'
'  會產生 5 個表單：
'    frm_資料建檔 / frm_搜尋列表 / frm_資料調閱 / frm_資料修改 / frm_主選單
'  產生後都可以再用「設計檢視」自由調整版面與顏色。
'==================================================================

' ---- 表單名稱（可自行修改） ----
Private Const FORM_ENTRY As String = "frm_資料建檔"
Private Const FORM_LIST As String = "frm_搜尋列表"
Private Const FORM_DETAIL As String = "frm_資料調閱"
Private Const FORM_EDIT As String = "frm_資料修改"
Private Const FORM_MENU As String = "frm_主選單"

' ---- 字型 ----
Private Const UI_FONT As String = "Microsoft JhengHei"

Private Enum UIKind
    ukEntry = 1
    ukList = 2
    ukDetail = 3
    ukEdit = 4
    ukMenu = 5
End Enum

Private mTable As String       ' 資料表名稱
Private mTitle As String       ' 畫面顯示名稱
Private mPK As String          ' 主索引欄位
Private mPKCap As String       ' 主索引欄位標題
Private mPKType As Integer     ' 主索引欄位型別
Private mCode As String        ' 產生中的程式碼
Private mStep As String        ' 目前進行到哪一步（出錯時顯示）

'==================================================================
'  主程式：游標放在這裡按 F5
'==================================================================
Public Sub BuildUI()
    Dim db As DAO.Database, tdf As DAO.TableDef
    Dim tname As String, ans As String, existed As String, fn As Variant

    Set db = CurrentDb
    tname = InputBox("請輸入要建立操作介面的「資料表名稱」：" & vbCrLf & vbCrLf & _
                     "目前資料庫中的資料表：" & vbCrLf & ListTables(db), "HW4 表單產生器")
    tname = Trim(tname)
    If Len(tname) = 0 Then Exit Sub
    If Not TableExists(db, tname) Then
        MsgBox "找不到資料表「" & tname & "」，請確認名稱是否正確。", vbExclamation, "HW4 表單產生器"
        Exit Sub
    End If
    Set tdf = db.TableDefs(tname)
    If UsableNames(tdf).Count = 0 Then
        MsgBox "這個資料表沒有可以放到表單上的欄位。", vbExclamation, "HW4 表單產生器"
        Exit Sub
    End If

    ans = InputBox("請輸入此資料表在畫面上要顯示的中文名稱" & vbCrLf & "（例如：學生資料、商品資料、會員資料）：", _
                   "HW4 表單產生器", tname)
    ans = Trim(ans)
    If Len(ans) = 0 Then ans = tname

    mTable = tname
    mTitle = Replace(Replace(ans, """", "'"), "`", "'")
    mPK = FindPK(tdf)
    mPKCap = FieldCaption(tdf.Fields(mPK))
    mPKType = tdf.Fields(mPK).Type

    For Each fn In Array(FORM_ENTRY, FORM_LIST, FORM_DETAIL, FORM_EDIT, FORM_MENU)
        If FormExists(CStr(fn)) Then existed = existed & vbCrLf & "　．" & fn
    Next
    If Len(existed) > 0 Then
        If MsgBox("下列表單已經存在，繼續執行會「覆蓋」它們：" & existed & vbCrLf & vbCrLf & _
                  "確定要繼續嗎？", vbYesNo + vbExclamation + vbDefaultButton2, "HW4 表單產生器") = vbNo Then Exit Sub
    End If

    On Error GoTo EH
    DoCmd.Hourglass True
    CloseAllForms
    For Each fn In Array(FORM_ENTRY, FORM_LIST, FORM_DETAIL, FORM_EDIT, FORM_MENU)
        If FormExists(CStr(fn)) Then DoCmd.DeleteObject acForm, CStr(fn)
    Next

    BuildForm ukEntry
    BuildForm ukList
    BuildForm ukDetail
    BuildForm ukEdit
    BuildMenu
    DoCmd.Hourglass False

    If MsgBox("完成！已建立下列 5 個表單：" & vbCrLf & vbCrLf & _
              "　．" & FORM_MENU & vbCrLf & "　．" & FORM_ENTRY & vbCrLf & "　．" & FORM_LIST & vbCrLf & _
              "　．" & FORM_DETAIL & vbCrLf & "　．" & FORM_EDIT & vbCrLf & vbCrLf & _
              "資料表：" & mTable & "　　主索引欄位：" & mPK & vbCrLf & vbCrLf & _
              "要把「" & FORM_MENU & "」設為開啟資料庫時自動顯示的表單嗎？", _
              vbYesNo + vbQuestion, "HW4 表單產生器") = vbYes Then
        SetStartup FORM_MENU
    End If
    DoCmd.OpenForm FORM_MENU
    Exit Sub

EH:
    DoCmd.Hourglass False
    MsgBox "建立表單時發生錯誤：" & vbCrLf & Err.Number & " - " & Err.Description & vbCrLf & vbCrLf & _
           "出錯步驟：" & mStep, vbCritical, "HW4 表單產生器"
End Sub

'==================================================================
'  建立 建檔 / 列表 / 調閱 / 修改 表單
'==================================================================
Private Sub BuildForm(ByVal kind As Integer)
    Dim frm As Form, tmp As String, fw As Long, dh As Long
    Dim tdf As DAO.TableDef, cols As Collection

    Set tdf = CurrentDb.TableDefs(mTable)
    mStep = KindName(kind) & "：建立表單"
    Set frm = CreateForm()
    tmp = frm.Name
    mStep = KindName(kind) & "：加入表單首/尾"
    EnsureHdrFtr frm
    Set frm = Forms(tmp)          ' 重新取得表單物件（避免參照失效）

    mStep = KindName(kind) & "：設定表單屬性"
    ' ---- 表單基本屬性 ----
    frm.RecordSource = mTable
    frm.Caption = mTitle & "｜" & KindName(kind)
    frm.RecordSelectors = False        ' 關閉記錄選取器
    frm.NavigationButtons = False      ' 關閉記錄導覽按鈕
    frm.DividingLines = False
    frm.AutoCenter = True
    frm.AutoResize = True
    frm.HasModule = True
    SetProp frm, "AllowDatasheetView", False

    Select Case kind
        Case ukEntry      ' 資料建檔：只能新增
            frm.DefaultView = 0
            frm.DataEntry = True
            frm.AllowAdditions = True
            frm.AllowEdits = True
            frm.AllowDeletions = True
        Case ukList       ' 搜尋列表：連續表單
            frm.DefaultView = 1
            frm.AllowAdditions = False
            frm.AllowEdits = True          ' 讓表頭的搜尋框可輸入；資料欄位另外鎖定
            frm.AllowDeletions = True
        Case ukDetail     ' 資料調閱：唯讀
            frm.DefaultView = 0
            frm.AllowAdditions = False
            frm.AllowEdits = False
            frm.AllowDeletions = True
        Case ukEdit       ' 資料修改
            frm.DefaultView = 0
            frm.AllowAdditions = True
            frm.AllowEdits = True
            frm.AllowDeletions = True
    End Select

    ' ---- 版面 ----
    mStep = KindName(kind) & "：排版欄位與控制項"
    If kind = ukList Then
        Set cols = ListColumns(tdf, fw)
        frm.Width = fw
        MakeHeader frm, kind, fw, T(3.8)
        MakeSearchBar frm, tdf
        dh = MakeListRows(frm, tdf, cols)
        frm.ScrollBars = 2                 ' 只顯示垂直捲軸
        SetProp frm.Section(acDetail), "AlternateBackColor", RGB(237, 243, 250)
    Else
        fw = SingleWidth(tdf)
        frm.Width = fw
        MakeHeader frm, kind, fw, T(2.1)
        dh = LayoutFields(frm, tdf, kind, fw)
        If dh > T(13) Then frm.ScrollBars = 2 Else frm.ScrollBars = 0
    End If
    frm.Section(acDetail).Height = dh
    frm.Section(acDetail).BackColor = RGB(255, 255, 255)
    mStep = KindName(kind) & "：建立表單尾"
    MakeFooter frm, kind, fw

    ' ---- 事件 ----
    mStep = KindName(kind) & "：設定事件"
    SetProp frm, "OnLoad", "[Event Procedure]"
    SetProp frm, "OnCurrent", "[Event Procedure]"
    SetProp frm, "AfterInsert", "[Event Procedure]"
    If kind = ukEntry Or kind = ukEdit Then
        SetProp frm, "BeforeUpdate", "[Event Procedure]"
        SetProp frm, "OnError", "[Event Procedure]"
    Else
        SetProp frm, "OnActivate", "[Event Procedure]"
    End If

    mStep = KindName(kind) & "：寫入程式碼"
    WriteModule frm, FormCode(kind, tdf)
    mStep = KindName(kind) & "：儲存並命名"
    DoCmd.Close acForm, tmp, acSaveYes
    DoCmd.Rename FormNameOf(kind), acForm, tmp
End Sub

'==================================================================
'  建立主選單
'==================================================================
Private Sub BuildMenu()
    Dim frm As Form, tmp As String, fw As Long, i As Long, x As Long, y As Long
    Dim caps As Variant, descs As Variant, l As Control

    mStep = "主選單：建立表單"
    Set frm = CreateForm()
    tmp = frm.Name
    EnsureHdrFtr frm
    Set frm = Forms(tmp)
    mStep = "主選單：排版"
    fw = T(17)
    frm.Width = fw
    frm.Caption = mTitle & "｜主選單"
    frm.RecordSelectors = False
    frm.NavigationButtons = False
    frm.DividingLines = False
    frm.ScrollBars = 0
    frm.AutoCenter = True
    frm.HasModule = True

    MakeHeader frm, ukMenu, fw, T(2.1)

    caps = Array("資料建檔（新增資料）", "搜尋列表（篩選查詢）", "資料調閱（詳細內容）", "資料修改（內容更新）")
    descs = Array("輸入一筆新的資料", "依關鍵字篩選並列出資料", "以唯讀方式檢視完整內容", "修改既有資料並儲存")
    For i = 0 To 3
        x = T(1) + (i Mod 2) * T(7.8)
        y = T(0.8) + (i \ 2) * T(2.6)
        MakeButton frm, acDetail, "cmdGo" & (i + 1), CStr(caps(i)), x, y, T(7.2), T(1.3), KindColor(i + 1), 12
        MakeLabel frm, acDetail, "lblGo" & (i + 1), CStr(descs(i)), x, y + T(1.35), T(7.2), T(0.6), 10, RGB(118, 118, 118), False, 2
    Next
    Set l = MakeLabel(frm, acDetail, "lblInfo", "資料筆數讀取中...", T(1), T(6.2), fw - T(2), T(0.75), 12, RGB(31, 56, 100), True, 2)
    frm.Section(acDetail).Height = T(7.3)
    frm.Section(acDetail).BackColor = RGB(255, 255, 255)

    frm.Section(acFooter).Height = T(1.2)
    frm.Section(acFooter).BackColor = RGB(242, 242, 242)
    MakeRect frm, acFooter, 0, 0, fw, T(0.06), KindColor(ukMenu)
    MakeLabel frm, acFooter, "lblCredit", "HW4 使用者操作介面　資料表：" & mTable, T(0.5), T(0.35), T(10), T(0.6), 9, RGB(118, 118, 118)
    MakeButton frm, acFooter, "cmdClose", "關閉", fw - T(3), T(0.25), T(2.5), T(0.7), RGB(66, 66, 66)

    SetProp frm, "OnLoad", "[Event Procedure]"
    SetProp frm, "OnActivate", "[Event Procedure]"
    mStep = "主選單：寫入程式碼"
    WriteModule frm, MenuCode()
    mStep = "主選單：儲存並命名"
    DoCmd.Close acForm, tmp, acSaveYes
    DoCmd.Rename FORM_MENU, acForm, tmp
End Sub

'==================================================================
'  版面元件
'==================================================================
Private Sub MakeHeader(frm As Form, ByVal kind As Integer, ByVal fw As Long, ByVal hh As Long)
    Dim c As Control
    frm.Section(acHeader).Height = hh
    frm.Section(acHeader).BackColor = RGB(242, 242, 242)
    MakeRect frm, acHeader, 0, 0, fw, T(1.85), KindColor(kind)          ' 色帶
    MakeRect frm, acHeader, 0, T(1.85), fw, T(0.1), RGB(255, 193, 7)    ' 金色飾條
    MakeLabel frm, acHeader, "lblTitle", mTitle & "｜" & KindName(kind), T(0.5), T(0.15), fw - T(5.5), T(1), 20, vbWhite, True
    MakeLabel frm, acHeader, "lblSub", KindHint(kind), T(0.55), T(1.15), fw - T(1), T(0.6), 10, RGB(235, 235, 235)

    Set c = CreateControl(frm.Name, acTextBox, acHeader, "", "", fw - T(4.6), T(0.4), T(4.2), T(0.6))
    c.Name = "txtToday"
    c.ControlSource = "=""今天：""&Format(Date(),""yyyy/mm/dd"")"
    SetProp c, "FontName", UI_FONT
    SetProp c, "FontSize", 10
    SetProp c, "ForeColor", vbWhite
    SetProp c, "BackStyle", 0
    SetProp c, "BorderStyle", 0
    SetProp c, "TextAlign", 3
    SetProp c, "Locked", True
    SetProp c, "TabStop", False
End Sub

Private Sub MakeFooter(frm As Form, ByVal kind As Integer, ByVal fw As Long)
    Dim x As Long, y As Long, bw As Long, nav As Long

    frm.Section(acFooter).Height = T(2.2)
    frm.Section(acFooter).BackColor = RGB(242, 242, 242)
    MakeRect frm, acFooter, 0, 0, fw, T(0.06), KindColor(kind)

    ' 第一列：翻頁按鈕 + 目前位置
    nav = RGB(84, 110, 122)
    y = T(0.3): bw = T(2.3): x = T(0.4)
    MakeButton frm, acFooter, "cmdFirst", "|< 第一筆", x, y, bw, T(0.75), nav: x = x + bw + T(0.12)
    MakeButton frm, acFooter, "cmdPrev", "< 上一筆", x, y, bw, T(0.75), nav: x = x + bw + T(0.12)
    MakeButton frm, acFooter, "cmdNext", "下一筆 >", x, y, bw, T(0.75), nav: x = x + bw + T(0.12)
    MakeButton frm, acFooter, "cmdLast", "最後一筆 >|", x, y, bw, T(0.75), nav: x = x + bw + T(0.12)
    MakeLabel frm, acFooter, "lblPos", "第 0 筆 / 共 0 筆", x + T(0.2), y + T(0.08), fw - x - T(0.6), T(0.65), 11, RGB(31, 56, 100), True, 3

    ' 第二列：資料操作按鈕
    y = T(1.25): x = T(0.4)
    Select Case kind
        Case ukEntry
            Btn frm, "cmdNew", "新增下一筆", x, y, RGB(46, 125, 50)
            Btn frm, "cmdDelete", "刪除紀錄", x, y, RGB(198, 40, 40)
            Btn frm, "cmdSave", "儲存資料", x, y, RGB(21, 101, 192)
            Btn frm, "cmdUndo", "清除重填", x, y, RGB(117, 117, 117)
        Case ukEdit
            Btn frm, "cmdNew", "新增紀錄", x, y, RGB(46, 125, 50)
            Btn frm, "cmdDelete", "刪除紀錄", x, y, RGB(198, 40, 40)
            Btn frm, "cmdSave", "更新儲存", x, y, RGB(21, 101, 192)
            Btn frm, "cmdUndo", "復原變更", x, y, RGB(117, 117, 117)
        Case ukDetail
            Btn frm, "cmdNew", "新增紀錄", x, y, RGB(46, 125, 50)
            Btn frm, "cmdDelete", "刪除紀錄", x, y, RGB(198, 40, 40)
            Btn frm, "cmdEdit", "修改此筆", x, y, RGB(230, 81, 0)
        Case ukList
            Btn frm, "cmdNew", "新增紀錄", x, y, RGB(46, 125, 50)
            Btn frm, "cmdDelete", "刪除紀錄", x, y, RGB(198, 40, 40)
            Btn frm, "cmdView", "調閱詳細", x, y, RGB(0, 121, 107)
            Btn frm, "cmdEdit", "修改此筆", x, y, RGB(230, 81, 0)
    End Select
    x = fw - T(0.4) - T(2.5)
    MakeButton frm, acFooter, "cmdClose", "關閉", x, y, T(2.5), T(0.75), RGB(66, 66, 66)
    x = x - T(0.15) - T(2.5)
    MakeButton frm, acFooter, "cmdMenu", "回主選單", x, y, T(2.5), T(0.75), RGB(31, 56, 100)
End Sub

Private Sub Btn(frm As Form, ByVal nm As String, ByVal cap As String, ByRef x As Long, ByVal y As Long, ByVal clr As Long)
    MakeButton frm, acFooter, nm, cap, x, y, T(2.5), T(0.75), clr
    x = x + T(2.5) + T(0.15)
End Sub

' 單筆表單：欄位排版（欄位多於 8 個時分兩欄）
Private Function LayoutFields(frm As Form, tdf As DAO.TableDef, ByVal kind As Integer, ByVal fw As Long) As Long
    Dim nm As Collection, i As Long, n As Long, cols As Long, perCol As Long
    Dim lblW As Long, ctlW As Long, colW As Long, x0 As Long, c As Long, h As Long
    Dim y(0 To 1) As Long

    Set nm = UsableNames(tdf)
    n = nm.Count
    If n > 8 Then cols = 2 Else cols = 1
    perCol = (n + cols - 1) \ cols
    lblW = T(3.2): ctlW = T(6.5)
    colW = lblW + ctlW + T(0.6)
    x0 = (fw - cols * colW) \ 2
    If x0 < T(0.4) Then x0 = T(0.4)
    y(0) = T(0.5): y(1) = T(0.5)
    For i = 1 To n
        If i <= perCol Then c = 0 Else c = 1
        h = AddField(frm, tdf.Fields(nm(i)), kind, acDetail, x0 + c * colW, y(c), lblW, ctlW, True, i)
        y(c) = y(c) + h + T(0.25)
    Next
    If y(1) > y(0) Then h = y(1) Else h = y(0)
    LayoutFields = h + T(0.3)
End Function

Private Function SingleWidth(tdf As DAO.TableDef) As Long
    Dim n As Long, fw As Long
    n = UsableNames(tdf).Count
    If n > 8 Then fw = 2 * T(10.3) + T(0.8) Else fw = T(10.3) + T(0.8)
    If fw < T(21) Then fw = T(21)
    SingleWidth = fw
End Function

' 列表：決定要顯示哪些欄位（太寬的放不下就不放）
Private Function ListColumns(tdf As DAO.TableDef, ByRef fw As Long) As Collection
    Dim c As New Collection, fld As DAO.Field, x As Long, w1 As Long
    x = T(0.4)
    For Each fld In tdf.Fields
        If UsableField(fld) And fld.Type <> dbMemo Then
            w1 = ListColWidth(fld)
            If x + w1 > T(27) Then Exit For
            c.Add fld.Name
            x = x + w1
        End If
    Next
    fw = x + T(0.8)
    If fw < T(21) Then fw = T(21)
    Set ListColumns = c
End Function

Private Function ListColWidth(fld As DAO.Field) As Long
    Dim dc As Integer, w As Long
    dc = CInt(Nz(PropVal(fld, "DisplayControl"), 0))
    Select Case fld.Type
        Case dbBoolean: w = T(1.6)
        Case dbDate: w = T(2.8)
        Case dbCurrency: w = T(2.8)
        Case dbText
            w = T(0.28 * fld.Size + 0.6)
            If w < T(2.2) Then w = T(2.2)
            If w > T(5) Then w = T(5)
        Case Else: w = T(2.4)
    End Select
    If (dc = acComboBox Or dc = acListBox) And fld.Type <> dbBoolean Then w = T(3.6)
    ListColWidth = w
End Function

' 列表：表頭搜尋列
Private Sub MakeSearchBar(frm As Form, tdf As DAO.TableDef)
    Dim c As Control, y As Long, rs As String, fld As DAO.Field

    y = T(2.1)
    rs = """（全部欄位）"""
    For Each fld In tdf.Fields
        If UsableField(fld) Then rs = rs & ";""" & FieldCaption(fld) & """"
    Next

    MakeLabel frm, acHeader, "lblSF", "搜尋欄位：", T(0.3), y + T(0.08), T(2.3), T(0.6), 11, RGB(64, 64, 64), True, 3
    Set c = CreateControl(frm.Name, acComboBox, acHeader, "", "", T(2.6), y, T(4), T(0.7))
    c.Name = "cboField"
    SetProp c, "RowSourceType", "Value List"
    SetProp c, "RowSource", rs
    SetProp c, "LimitToList", True
    SetProp c, "DefaultValue", """（全部欄位）"""
    SetProp c, "FontName", UI_FONT
    SetProp c, "FontSize", 11
    SetProp c, "AfterUpdate", "[Event Procedure]"
    SetProp c, "ControlTipText", "選擇要搜尋的欄位"

    MakeLabel frm, acHeader, "lblKW", "關鍵字：", T(6.7), y + T(0.08), T(1.9), T(0.6), 11, RGB(64, 64, 64), True, 3
    Set c = CreateControl(frm.Name, acTextBox, acHeader, "", "", T(8.6), y, T(5), T(0.7))
    c.Name = "txtKeyword"
    SetProp c, "FontName", UI_FONT
    SetProp c, "FontSize", 11
    SetProp c, "OnKeyDown", "[Event Procedure]"
    SetProp c, "ControlTipText", "輸入關鍵字後按 Enter 或「搜尋」"

    MakeButton frm, acHeader, "cmdSearch", "搜尋", T(13.8), y, T(2.2), T(0.7), RGB(21, 101, 192)
    MakeButton frm, acHeader, "cmdClear", "清除條件", T(16.15), y, T(2.4), T(0.7), RGB(117, 117, 117)
End Sub

' 列表：欄位標題 + 資料列
Private Function MakeListRows(frm As Form, tdf As DAO.TableDef, cols As Collection) As Long
    Dim i As Long, x As Long, w As Long, fld As DAO.Field, l As Control
    x = T(0.4)
    For i = 1 To cols.Count
        Set fld = tdf.Fields(cols(i))
        w = ListColWidth(fld)
        Set l = MakeLabel(frm, acHeader, "hdr" & i, FieldCaption(fld), x, T(3.0), w - T(0.05), T(0.7), 10, RGB(31, 56, 100), True, 2)
        SetProp l, "BackStyle", 1
        SetProp l, "BackColor", RGB(221, 235, 247)
        SetProp l, "OnClick", "=SortBy(""" & fld.Name & """)"
        SetProp l, "ControlTipText", "點一下依「" & FieldCaption(fld) & "」排序（再點一下反向）"
        AddField frm, fld, ukList, acDetail, x, T(0.05), 0, w - T(0.05), False, i
        x = x + w
    Next
    MakeListRows = T(0.75)
End Function

' 放一個欄位（含標籤、格式化）
Private Function AddField(frm As Form, fld As DAO.Field, ByVal kind As Integer, ByVal sect As Integer, _
        ByVal x As Long, ByVal y As Long, ByVal lblW As Long, ByVal ctlW As Long, _
        ByVal withLabel As Boolean, ByVal idx As Long) As Long
    Dim ctype As Integer, ctl As Control, lbl As Control
    Dim h As Long, w As Long, cx As Long, cy As Long
    Dim dc As Integer, ro As Boolean, req As Boolean, cap As String, d As String, p As Variant

    cap = FieldCaption(fld)
    dc = CInt(Nz(PropVal(fld, "DisplayControl"), 0))
    If fld.Type = dbBoolean Then
        ctype = acCheckBox
    ElseIf dc = acComboBox Or dc = acListBox Then
        ctype = acComboBox
    Else
        ctype = acTextBox
    End If
    ro = ((fld.Attributes And dbAutoIncrField) <> 0) Or (Len(PropStr(fld, "Expression")) > 0)
    req = fld.Required And Not ro And ctype <> acCheckBox

    If kind = ukList Then h = T(0.6) Else h = T(0.75)
    w = ctlW
    If withLabel Then
        If fld.Type = dbMemo Then h = T(1.9)
        If ctype = acTextBox Then w = FieldWidth(fld, ctlW)
    End If
    If withLabel Then cx = x + lblW Else cx = x
    cy = y

    If ctype = acCheckBox Then
        If Not withLabel Then cx = x + (ctlW - T(0.45)) \ 2
        cy = y + T(0.15)
        Set ctl = CreateControl(frm.Name, acCheckBox, sect, "", fld.Name, cx, cy)
    Else
        Set ctl = CreateControl(frm.Name, ctype, sect, "", fld.Name, cx, cy, w, h)
        SetProp ctl, "FontName", UI_FONT
        If kind = ukList Then SetProp ctl, "FontSize", 10 Else SetProp ctl, "FontSize", 11
        SetProp ctl, "ForeColor", RGB(38, 38, 38)
        SetProp ctl, "SpecialEffect", 0
        SetProp ctl, "BorderStyle", 1
        SetProp ctl, "BorderColor", RGB(191, 191, 191)
    End If
    ctl.Name = "fld" & idx

    If ctype = acTextBox Then ApplyFormat ctl, fld, (fld.Name = mPK)
    If ctype = acComboBox Then        ' 查閱欄位 → 下拉式清單
        For Each p In Array("RowSourceType", "RowSource", "BoundColumn", "ColumnCount", "ColumnWidths", _
                            "ColumnHeads", "ListRows", "ListWidth", "LimitToList")
            If HasProp(fld, CStr(p)) Then SetProp ctl, CStr(p), fld.Properties(CStr(p)).Value
        Next
    End If
    If fld.Type = dbMemo And kind <> ukList Then
        SetProp ctl, "ScrollBars", 2
        SetProp ctl, "EnterKeyBehavior", True
    End If
    d = PropStr(fld, "Description")
    If Len(d) > 0 Then
        SetProp ctl, "StatusBarText", Left(d, 255)
        SetProp ctl, "ControlTipText", Left(d, 255)
    End If
    If req And (kind = ukEntry Or kind = ukEdit) Then ctl.Tag = "req:" & cap
    If ro Then                          ' 自動編號 / 計算欄位 → 唯讀
        SetProp ctl, "Locked", True
        SetProp ctl, "TabStop", False
        SetProp ctl, "BackColor", RGB(242, 242, 242)
    End If
    Select Case kind
        Case ukList
            SetProp ctl, "Locked", True
            SetProp ctl, "BorderStyle", 0
            SetProp ctl, "BackStyle", 0
            SetProp ctl, "OnDblClick", "=OpenDetail()"
        Case ukDetail
            SetProp ctl, "BackColor", RGB(248, 248, 248)
            SetProp ctl, "BorderColor", RGB(217, 217, 217)
    End Select

    If withLabel Then
        Set lbl = CreateControl(frm.Name, acLabel, sect, ctl.Name, "", x, y, lblW - T(0.2), T(0.75))
        lbl.Name = "lbl" & idx
        If req And (kind = ukEntry Or kind = ukEdit) Then
            lbl.Caption = cap & " *："
            SetProp lbl, "ForeColor", RGB(192, 0, 0)
        Else
            lbl.Caption = cap & "："
            SetProp lbl, "ForeColor", RGB(64, 64, 64)
        End If
        SetProp lbl, "FontName", UI_FONT
        SetProp lbl, "FontSize", 11
        SetProp lbl, "TextAlign", 3
    End If
    AddField = h
End Function

' 資料格式化：千分位、小數位數、日期格式、靠右對齊
Private Sub ApplyFormat(ctl As Control, fld As DAO.Field, ByVal isKey As Boolean)
    Select Case fld.Type
        Case dbByte, dbInteger, dbLong, 16
            If isKey Then SetProp ctl, "Format", "0" Else SetProp ctl, "Format", "#,##0"
            SetProp ctl, "DecimalPlaces", 0
            SetProp ctl, "TextAlign", 3
        Case dbSingle, dbDouble, dbDecimal
            SetProp ctl, "Format", "#,##0.00"
            SetProp ctl, "DecimalPlaces", 2
            SetProp ctl, "TextAlign", 3
        Case dbCurrency
            SetProp ctl, "Format", "$#,##0"
            SetProp ctl, "DecimalPlaces", 0
            SetProp ctl, "TextAlign", 3
        Case dbDate
            SetProp ctl, "Format", "yyyy/mm/dd"
            SetProp ctl, "ShowDatePicker", 1
            SetProp ctl, "TextAlign", 2
    End Select
End Sub

Private Function FieldWidth(fld As DAO.Field, ByVal maxW As Long) As Long
    Dim w As Long
    Select Case fld.Type
        Case dbText
            w = T(0.32 * fld.Size + 0.8)
            If w < T(3) Then w = T(3)
            If w > maxW Then w = maxW
        Case dbMemo
            w = maxW
        Case Else
            w = T(3.8)
    End Select
    FieldWidth = w
End Function

Private Function MakeLabel(frm As Form, ByVal sect As Integer, ByVal nm As String, ByVal cap As String, _
        ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, _
        Optional ByVal fsize As Integer = 11, Optional ByVal fcolor As Long = 4210752, _
        Optional ByVal bold As Boolean = False, Optional ByVal align As Integer = 1) As Control
    Dim c As Control
    Set c = CreateControl(frm.Name, acLabel, sect, "", "", x, y, w, h)
    c.Caption = cap
    If Len(nm) > 0 Then c.Name = nm
    SetProp c, "FontName", UI_FONT
    SetProp c, "FontSize", fsize
    SetProp c, "ForeColor", fcolor
    If bold Then SetProp c, "FontWeight", 700 Else SetProp c, "FontWeight", 400
    SetProp c, "TextAlign", align
    SetProp c, "BackStyle", 0
    Set MakeLabel = c
End Function

Private Function MakeButton(frm As Form, ByVal sect As Integer, ByVal nm As String, ByVal cap As String, _
        ByVal x As Long, ByVal y As Long, ByVal w As Long, ByVal h As Long, ByVal clr As Long, _
        Optional ByVal fsize As Integer = 10) As Control
    Dim c As Control
    Set c = CreateControl(frm.Name, acCommandButton, sect, "", "", x, y, w, h)
    c.Name = nm
    c.Caption = cap
    SetProp c, "OnClick", "[Event Procedure]"
    SetProp c, "FontName", UI_FONT
    SetProp c, "FontSize", fsize
    SetProp c, "FontWeight", 700
    SetProp c, "UseTheme", True
    SetProp c, "BackColor", clr
    SetProp c, "BorderColor", clr
    SetProp c, "HoverColor", Shade(clr, 0.25)
    SetProp c, "PressedColor", Shade(clr, -0.2)
    SetProp c, "ForeColor", vbWhite
    SetProp c, "HoverForeColor", vbWhite
    SetProp c, "PressedForeColor", vbWhite
    SetProp c, "CursorOnHover", 1
    Set MakeButton = c
End Function

Private Function MakeRect(frm As Form, ByVal sect As Integer, ByVal x As Long, ByVal y As Long, _
        ByVal w As Long, ByVal h As Long, ByVal clr As Long) As Control
    Dim c As Control
    Set c = CreateControl(frm.Name, acRectangle, sect, "", "", x, y, w, h)
    SetProp c, "BackStyle", 1
    SetProp c, "BackColor", clr
    SetProp c, "BorderStyle", 0
    SetProp c, "SpecialEffect", 0
    Set MakeRect = c
End Function

'==================================================================
'  產生表單模組程式碼（` 會被換成雙引號，{XXX} 會被換成實際名稱）
'==================================================================
Private Function FormCode(ByVal kind As Integer, tdf As DAO.TableDef) As String
    Dim fld As DAO.Field
    mCode = ""
    Ln "Option Compare Database"
    Ln "Option Explicit"
    Ln "' 本程式碼由 modBuildUI 自動產生，可自行修改"
    Ln ""
    Ln "Private Const KIND As Integer = " & kind
    If kind = ukList Then Ln "Private mSortFld As String, mSortDesc As Boolean"
    Ln ""
    Ln "Private Sub Form_Load()"
    Ln "    UpdatePos"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub Form_Current()"
    Ln "    UpdatePos"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub Form_AfterInsert()"
    Ln "    UpdatePos"
    Ln "End Sub"
    Ln ""
    Ln "' 目前表單內的資料筆數"
    Ln "Private Function RecCount() As Long"
    Ln "    On Error Resume Next"
    Ln "    Dim rs As DAO.Recordset"
    Ln "    Set rs = Me.RecordsetClone"
    Ln "    If Not (rs.BOF And rs.EOF) Then rs.MoveLast"
    Ln "    RecCount = rs.RecordCount"
    Ln "End Function"
    Ln ""
    Ln "' 顯示：目前第幾筆 / 總筆數（或符合條件筆數）"
    Ln "Public Sub UpdatePos()"
    Ln "    On Error Resume Next"
    Ln "    Dim n As Long, total As Long, s As String"
    Ln "    n = RecCount()"
    Ln "    total = DCount(`*`, `[{TABLE}]`)"
    Ln "    If KIND = 1 Then"
    Ln "        If Me.NewRecord Then"
    Ln "            s = `● 建檔模式：本次已新增 ` & n & ` 筆（資料表共 ` & Format(total, `#,##0`) & ` 筆）`"
    Ln "        Else"
    Ln "            s = `本次新增 第 ` & Me.CurrentRecord & ` 筆 / 共 ` & n & ` 筆（資料表共 ` & Format(total, `#,##0`) & ` 筆）`"
    Ln "        End If"
    Ln "    ElseIf Me.NewRecord Then"
    Ln "        s = `● 新增紀錄中（資料表共 ` & Format(total, `#,##0`) & ` 筆）`"
    Ln "    ElseIf n = 0 Then"
    Ln "        s = `查無資料（共 0 筆）`"
    Ln "    ElseIf Me.FilterOn And Len(Me.Filter) > 0 Then"
    Ln "        s = `第 ` & Format(Me.CurrentRecord, `#,##0`) & ` 筆 / 符合條件 ` & Format(n, `#,##0`) & ` 筆（全部 ` & Format(total, `#,##0`) & ` 筆）`"
    Ln "    Else"
    Ln "        s = `第 ` & Format(Me.CurrentRecord, `#,##0`) & ` 筆 / 共 ` & Format(n, `#,##0`) & ` 筆`"
    Ln "    End If"
    Ln "    Me.lblPos.Caption = s"
    Ln "End Sub"
    Ln ""
    Ln "'---------------- 翻頁 ----------------"
    Ln "Private Sub cmdFirst_Click()"
    Ln "    GoRec acFirst"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub cmdPrev_Click()"
    Ln "    GoRec acPrevious"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub cmdNext_Click()"
    Ln "    GoRec acNext"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub cmdLast_Click()"
    Ln "    GoRec acLast"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub GoRec(ByVal where As Integer)"
    Ln "    On Error GoTo EH"
    Ln "    Dim n As Long"
    Ln "    If Me.Dirty Then Me.Dirty = False"
    Ln "    n = RecCount()"
    Ln "    If n = 0 Then"
    Ln "        MsgBox `目前沒有任何資料。`, vbInformation, `提示`"
    Ln "        Exit Sub"
    Ln "    End If"
    Ln "    Select Case where"
    Ln "        Case acPrevious"
    Ln "            If Me.CurrentRecord <= 1 And Not Me.NewRecord Then"
    Ln "                MsgBox `已經是第一筆了。`, vbInformation, `提示`"
    Ln "                Exit Sub"
    Ln "            End If"
    Ln "        Case acNext"
    Ln "            If Me.NewRecord Or Me.CurrentRecord >= n Then"
    Ln "                MsgBox `已經是最後一筆了。`, vbInformation, `提示`"
    Ln "                Exit Sub"
    Ln "            End If"
    Ln "    End Select"
    Ln "    DoCmd.GoToRecord acDataForm, Me.Name, where"
    Ln "    Exit Sub"
    Ln "EH:"
    Ln "    If Err.Number <> 2101 And Err.Number <> 2115 And Err.Number <> 2501 Then"
    Ln "        MsgBox Err.Description, vbExclamation, `無法移動`"
    Ln "    End If"
    Ln "End Sub"
    Ln ""
    Ln "'---------------- 刪除（會再次確認） ----------------"
    Ln "Private Sub cmdDelete_Click()"
    Ln "    On Error GoTo EH"
    Ln "    Dim pos As Long"
    Ln "    If Me.NewRecord Then"
    Ln "        If Me.Dirty Then"
    Ln "            Me.Undo"
    Ln "            MsgBox `已取消尚未儲存的新資料。`, vbInformation, `提示`"
    Ln "        Else"
    Ln "            MsgBox `目前是空白的新紀錄，沒有可刪除的資料。`, vbInformation, `提示`"
    Ln "        End If"
    Ln "        Exit Sub"
    Ln "    End If"
    Ln "    If MsgBox(`確定要刪除這筆資料嗎？` & vbCrLf & vbCrLf & `{PKCAP}：` & Nz(Me![{PK}], ``) & vbCrLf & vbCrLf & `※ 刪除後將無法復原！`, vbYesNo + vbExclamation + vbDefaultButton2, `刪除確認`) = vbNo Then Exit Sub"
    Ln "    If Me.Dirty Then Me.Undo"
    Ln "    pos = Me.CurrentRecord"
    Ln "    With Me.RecordsetClone"
    Ln "        .Bookmark = Me.Bookmark"
    Ln "        .Delete"
    Ln "    End With"
    Ln "    Me.Requery"
    Ln "    If pos > RecCount() Then pos = RecCount()"
    Ln "    If pos > 1 Then DoCmd.GoToRecord acDataForm, Me.Name, acGoTo, pos"
    Ln "    UpdatePos"
    Ln "    MsgBox `資料已刪除。`, vbInformation, `完成`"
    Ln "    Exit Sub"
    Ln "EH:"
    Ln "    If Err.Number = 3200 Then"
    Ln "        MsgBox `這筆資料在其他資料表中仍有相關紀錄（參考完整性），無法刪除。`, vbExclamation, `刪除失敗`"
    Ln "    Else"
    Ln "        MsgBox `無法刪除這筆資料：` & vbCrLf & Err.Description, vbExclamation, `刪除失敗`"
    Ln "    End If"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub cmdMenu_Click()"
    Ln "    DoCmd.OpenForm `{MENU}`"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub cmdClose_Click()"
    Ln "    On Error Resume Next"
    Ln "    If Me.Dirty Then Me.Dirty = False"
    Ln "    If Me.Dirty Then Exit Sub"
    Ln "    DoCmd.Close acForm, Me.Name"
    Ln "End Sub"
    Ln ""

    If kind = ukEntry Or kind = ukEdit Then
        Ln "'---------------- 新增 / 儲存 / 復原 ----------------"
        Ln "Private Sub cmdNew_Click()"
        Ln "    On Error GoTo EH"
        Ln "    If Me.Dirty Then Me.Dirty = False"
        Ln "    DoCmd.GoToRecord acDataForm, Me.Name, acNewRec"
        Ln "    Exit Sub"
        Ln "EH:"
        Ln "    If Err.Number <> 2101 And Err.Number <> 2115 Then MsgBox Err.Description, vbExclamation, `錯誤`"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub cmdSave_Click()"
        Ln "    On Error GoTo EH"
        Ln "    If Not Me.Dirty Then"
        Ln "        MsgBox `資料沒有任何變更，不需要儲存。`, vbInformation, `提示`"
        Ln "        Exit Sub"
        Ln "    End If"
        Ln "    Me.Dirty = False"
        Ln "    If Not Me.Dirty Then"
        Ln "        UpdatePos"
        Ln "        If KIND = 1 Then"
        Ln "            If MsgBox(`資料已儲存！` & vbCrLf & vbCrLf & `要繼續新增下一筆嗎？`, vbYesNo + vbInformation, `完成`) = vbYes Then"
        Ln "                DoCmd.GoToRecord acDataForm, Me.Name, acNewRec"
        Ln "            End If"
        Ln "        Else"
        Ln "            MsgBox `資料已儲存！`, vbInformation, `完成`"
        Ln "        End If"
        Ln "    End If"
        Ln "    Exit Sub"
        Ln "EH:"
        Ln "    If Err.Number <> 2101 And Err.Number <> 2115 Then MsgBox `儲存失敗：` & Err.Description, vbExclamation, `錯誤`"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub cmdUndo_Click()"
        Ln "    If Me.Dirty Then"
        Ln "        Me.Undo"
        Ln "        MsgBox `已復原尚未儲存的變更。`, vbInformation, `提示`"
        Ln "    Else"
        Ln "        MsgBox `目前沒有需要復原的變更。`, vbInformation, `提示`"
        Ln "    End If"
        Ln "End Sub"
        Ln ""
        Ln "' 儲存前：檢查必填欄位，並再次確認"
        Ln "Private Sub Form_BeforeUpdate(Cancel As Integer)"
        Ln "    Dim ctl As Control, msg As String, q As String, ans As VbMsgBoxResult"
        Ln "    For Each ctl In Me.Controls"
        Ln "        If Left(Nz(ctl.Tag, ``), 4) = `req:` Then"
        Ln "            If Len(Trim(Nz(ctl.Value, ``) & ``)) = 0 Then msg = msg & vbCrLf & `　．` & Mid(ctl.Tag, 5)"
        Ln "        End If"
        Ln "    Next"
        Ln "    If Len(msg) > 0 Then"
        Ln "        MsgBox `下列必填欄位尚未輸入：` & msg, vbExclamation, `資料不完整`"
        Ln "        Cancel = True"
        Ln "        Exit Sub"
        Ln "    End If"
        Ln "    If Me.NewRecord Then"
        Ln "        q = `確定要新增這筆資料嗎？`"
        Ln "    Else"
        Ln "        q = `確定要儲存對這筆資料的修改嗎？`"
        Ln "    End If"
        Ln "    ans = MsgBox(q & vbCrLf & vbCrLf & `【是】儲存　【否】放棄變更　【取消】返回繼續編輯`, vbYesNoCancel + vbQuestion, `儲存確認`)"
        Ln "    If ans = vbCancel Then"
        Ln "        Cancel = True"
        Ln "    ElseIf ans = vbNo Then"
        Ln "        Cancel = True"
        Ln "        Me.Undo"
        Ln "    End If"
        Ln "End Sub"
        Ln ""
        Ln "' 友善的錯誤訊息"
        Ln "Private Sub Form_Error(DataErr As Integer, Response As Integer)"
        Ln "    Select Case DataErr"
        Ln "        Case 3022"
        Ln "            MsgBox `有欄位的值與現有資料重複（例如「{PKCAP}」），請修改後再儲存。`, vbExclamation, `資料重複`"
        Ln "            Response = acDataErrContinue"
        Ln "        Case 2113, 2279"
        Ln "            MsgBox `輸入的值與欄位格式不符（例如數字欄位輸入了文字、日期格式錯誤）。`, vbExclamation, `格式錯誤`"
        Ln "            Response = acDataErrContinue"
        Ln "        Case 3314"
        Ln "            MsgBox `有必填欄位尚未輸入。`, vbExclamation, `資料不完整`"
        Ln "            Response = acDataErrContinue"
        Ln "    End Select"
        Ln "End Sub"
        Ln ""
    Else
        Ln "'---------------- 開啟其他頁面 ----------------"
        Ln "Private Sub Form_Activate()"
        Ln "    ReloadKeep"
        Ln "End Sub"
        Ln ""
        Ln "' 重新讀取資料（從其他頁面修改/刪除後回來時），並停留在原本那筆"
        Ln "Public Sub ReloadKeep()"
        Ln "    On Error Resume Next"
        Ln "    Dim k As Variant"
        Ln "    k = Null"
        Ln "    If Not Me.NewRecord Then k = Me![{PK}]"
        Ln "    Me.Requery"
        Ln "    If Not IsNull(k) Then Me.Recordset.FindFirst " & CritK("k")
        Ln "    UpdatePos"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub OpenAt(ByVal frmName As String)"
        Ln "    On Error GoTo EH"
        Ln "    Dim k As Variant"
        Ln "    If Me.NewRecord Or RecCount() = 0 Then"
        Ln "        MsgBox `請先選擇一筆資料。`, vbInformation, `提示`"
        Ln "        Exit Sub"
        Ln "    End If"
        Ln "    k = Me![{PK}]"
        Ln "    DoCmd.OpenForm frmName"
        Ln "    Forms(frmName).Recordset.FindFirst " & CritK("k")
        Ln "    Exit Sub"
        Ln "EH:"
        Ln "    MsgBox `無法開啟：` & Err.Description, vbExclamation, `錯誤`"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub cmdNew_Click()"
        Ln "    DoCmd.OpenForm `{ENTRY}`"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub cmdEdit_Click()"
        Ln "    OpenAt `{EDIT}`"
        Ln "End Sub"
        Ln ""
    End If

    If kind = ukList Then
        Ln "Private Sub cmdView_Click()"
        Ln "    OpenAt `{DETAIL}`"
        Ln "End Sub"
        Ln ""
        Ln "' 雙擊資料列 → 開啟詳細內容"
        Ln "Public Function OpenDetail()"
        Ln "    OpenAt `{DETAIL}`"
        Ln "End Function"
        Ln ""
        Ln "' 點欄位標題 → 排序（再點一次反向）"
        Ln "Public Function SortBy(ByVal fld As String)"
        Ln "    If mSortFld = fld Then mSortDesc = Not mSortDesc Else mSortDesc = False"
        Ln "    mSortFld = fld"
        Ln "    Me.OrderBy = `[` & fld & `]` & IIf(mSortDesc, ` DESC`, ``)"
        Ln "    Me.OrderByOn = True"
        Ln "End Function"
        Ln ""
        Ln "'---------------- 搜尋 / 篩選 ----------------"
        Ln "Private Sub cmdSearch_Click()"
        Ln "    DoSearch"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub txtKeyword_KeyDown(KeyCode As Integer, Shift As Integer)"
        Ln "    If KeyCode = vbKeyReturn Then"
        Ln "        KeyCode = 0"
        Ln "        Me.txtKeyword = Me.txtKeyword.Text"
        Ln "        DoSearch"
        Ln "    End If"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub cboField_AfterUpdate()"
        Ln "    If Len(Trim(Nz(Me.txtKeyword, ``))) > 0 Then DoSearch"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub cmdClear_Click()"
        Ln "    Me.txtKeyword = Null"
        Ln "    Me.cboField = `（全部欄位）`"
        Ln "    Me.Filter = ``"
        Ln "    Me.FilterOn = False"
        Ln "    UpdatePos"
        Ln "End Sub"
        Ln ""
        Ln "Private Sub DoSearch()"
        Ln "    On Error GoTo EH"
        Ln "    Dim kw As String, f As String, crit As String"
        Ln "    kw = Trim(Nz(Me.txtKeyword, ``))"
        Ln "    If Len(kw) = 0 Then"
        Ln "        cmdClear_Click"
        Ln "        Exit Sub"
        Ln "    End If"
        Ln "    f = Nz(Me.cboField, `（全部欄位）`)"
        Ln "    crit = BuildCrit(f, kw)"
        Ln "    If Len(crit) = 0 Then"
        Ln "        MsgBox `「` & f & `」無法用「` & kw & `」搜尋。` & vbCrLf & `（數字欄位請輸入數字、日期欄位請輸入日期、是/否欄位請輸入「是」或「否」）`, vbInformation, `提示`"
        Ln "        Exit Sub"
        Ln "    End If"
        Ln "    Me.Filter = crit"
        Ln "    Me.FilterOn = True"
        Ln "    UpdatePos"
        Ln "    If RecCount() = 0 Then MsgBox `找不到符合「` & kw & `」的資料。`, vbInformation, `搜尋結果`"
        Ln "    Exit Sub"
        Ln "EH:"
        Ln "    MsgBox `搜尋失敗：` & Err.Description, vbExclamation, `錯誤`"
        Ln "End Sub"
        Ln ""
        Ln "Private Function BuildCrit(ByVal f As String, ByVal kw As String) As String"
        Ln "    Dim s As String, c As String"
        Ln "    Select Case f"
        For Each fld In tdf.Fields
            If UsableField(fld) Then
                Ln "        Case `" & FieldCaption(fld) & "`"
                Ln "            BuildCrit = Crit1(`" & fld.Name & "`, " & fld.Type & ", kw)"
            End If
        Next
        Ln "        Case Else   ' 全部欄位"
        For Each fld In tdf.Fields
            If UsableField(fld) And fld.Type <> dbBoolean Then
                Ln "            c = Crit1(`" & fld.Name & "`, " & fld.Type & ", kw)"
                Ln "            If Len(c) > 0 Then s = s & ` OR ` & c"
            End If
        Next
        Ln "            If Len(s) > 0 Then BuildCrit = Mid(s, 5)"
        Ln "    End Select"
        Ln "End Function"
        Ln ""
        Ln "' 依欄位型別產生單一條件"
        Ln "Private Function Crit1(ByVal fld As String, ByVal typ As Integer, ByVal kw As String) As String"
        Ln "    Dim k As String"
        Ln "    Select Case typ"
        Ln "        Case 10, 12"
        Ln "            k = Replace(Replace(kw, `'`, `''`), `[`, `[[]`)"
        Ln "            Crit1 = `[` & fld & `] Like '*` & k & `*'`"
        Ln "        Case 2, 3, 4, 5, 6, 7, 16, 20"
        Ln "            If IsNumeric(kw) Then Crit1 = `[` & fld & `]=` & Trim(Str(CDbl(kw)))"
        Ln "        Case 8"
        Ln "            If IsDate(kw) Then Crit1 = `[` & fld & `]=#` & Format(CDate(kw), `mm\/dd\/yyyy`) & `#`"
        Ln "        Case 1"
        Ln "            Select Case LCase(kw)"
        Ln "                Case `是`, `y`, `yes`, `true`, `1`, `v`"
        Ln "                    Crit1 = `[` & fld & `]=True`"
        Ln "                Case `否`, `n`, `no`, `false`, `0`"
        Ln "                    Crit1 = `[` & fld & `]=False`"
        Ln "            End Select"
        Ln "    End Select"
        Ln "End Function"
        Ln ""
    End If

    FormCode = Finish(mCode)
End Function

Private Function MenuCode() As String
    Dim i As Integer, names As Variant
    mCode = ""
    Ln "Option Compare Database"
    Ln "Option Explicit"
    Ln "' 本程式碼由 modBuildUI 自動產生，可自行修改"
    Ln ""
    Ln "Private Sub Form_Load()"
    Ln "    ShowInfo"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub Form_Activate()"
    Ln "    ShowInfo"
    Ln "End Sub"
    Ln ""
    Ln "Private Sub ShowInfo()"
    Ln "    On Error Resume Next"
    Ln "    Me.lblInfo.Caption = `目前「{TITLE}」共有 ` & Format(DCount(`*`, `[{TABLE}]`), `#,##0`) & ` 筆資料`"
    Ln "End Sub"
    Ln ""
    names = Array("{ENTRY}", "{LIST}", "{DETAIL}", "{EDIT}")
    For i = 0 To 3
        Ln "Private Sub cmdGo" & (i + 1) & "_Click()"
        Ln "    DoCmd.OpenForm `" & names(i) & "`"
        Ln "End Sub"
        Ln ""
    Next
    Ln "Private Sub cmdClose_Click()"
    Ln "    DoCmd.Close acForm, Me.Name"
    Ln "End Sub"
    MenuCode = Finish(mCode)
End Function

Private Sub Ln(ByVal s As String)
    mCode = mCode & s & vbCrLf
End Sub

Private Function Finish(ByVal s As String) As String
    s = Replace(s, "{TABLE}", mTable)
    s = Replace(s, "{PKCAP}", mPKCap)
    s = Replace(s, "{PK}", mPK)
    s = Replace(s, "{TITLE}", mTitle)
    s = Replace(s, "{ENTRY}", FORM_ENTRY)
    s = Replace(s, "{LIST}", FORM_LIST)
    s = Replace(s, "{DETAIL}", FORM_DETAIL)
    s = Replace(s, "{EDIT}", FORM_EDIT)
    s = Replace(s, "{MENU}", FORM_MENU)
    Finish = Replace(s, "`", """")
End Function

' 依主索引型別產生「找到這筆」的條件式（程式碼文字）
Private Function CritK(ByVal v As String) As String
    Select Case mPKType
        Case dbText, dbMemo
            CritK = "`[{PK}]='` & Replace(" & v & ", `'`, `''`) & `'`"
        Case dbDate
            CritK = "`[{PK}]=#` & Format(" & v & ", `mm\/dd\/yyyy hh\:nn\:ss`) & `#`"
        Case Else
            CritK = "`[{PK}]=` & " & v
    End Select
End Function

Private Sub WriteModule(frm As Form, ByVal code As String)
    Dim m As Access.Module
    frm.HasModule = True
    Set m = frm.Module
    If m.CountOfLines > 0 Then m.DeleteLines 1, m.CountOfLines
    m.AddFromString code
End Sub

'==================================================================
'  小工具
'==================================================================
Private Function T(ByVal cmVal As Double) As Long     ' 公分 → twips
    T = CLng(cmVal * 567)
End Function

Private Function KindName(ByVal kind As Integer) As String
    Select Case kind
        Case ukEntry: KindName = "資料建檔"
        Case ukList: KindName = "搜尋列表"
        Case ukDetail: KindName = "資料調閱"
        Case ukEdit: KindName = "資料修改"
        Case Else: KindName = "主選單"
    End Select
End Function

Private Function KindHint(ByVal kind As Integer) As String
    Select Case kind
        Case ukEntry: KindHint = "新增一筆「" & mTitle & "」資料　標示 * 者為必填欄位，輸入完成請按「儲存資料」"
        Case ukList: KindHint = "輸入關鍵字篩選資料　點欄位標題可排序　雙擊資料列可開啟詳細內容"
        Case ukDetail: KindHint = "檢視資料的詳細內容（唯讀模式）　如需修改請按「修改此筆」"
        Case ukEdit: KindHint = "修改資料後請按「更新儲存」，儲存前系統會再次確認"
        Case Else: KindHint = "請選擇要執行的功能"
    End Select
End Function

Private Function KindColor(ByVal kind As Integer) As Long
    Select Case kind
        Case ukEntry: KindColor = RGB(46, 125, 50)      ' 綠
        Case ukList: KindColor = RGB(21, 101, 192)      ' 藍
        Case ukDetail: KindColor = RGB(0, 121, 107)     ' 青
        Case ukEdit: KindColor = RGB(230, 81, 0)        ' 橘
        Case Else: KindColor = RGB(31, 56, 100)         ' 深藍
    End Select
End Function

Private Function FormNameOf(ByVal kind As Integer) As String
    Select Case kind
        Case ukEntry: FormNameOf = FORM_ENTRY
        Case ukList: FormNameOf = FORM_LIST
        Case ukDetail: FormNameOf = FORM_DETAIL
        Case ukEdit: FormNameOf = FORM_EDIT
        Case Else: FormNameOf = FORM_MENU
    End Select
End Function

Private Function Shade(ByVal clr As Long, ByVal pct As Double) As Long
    Dim r As Long, g As Long, b As Long
    r = clr And &HFF&
    g = (clr \ &H100&) And &HFF&
    b = (clr \ &H10000) And &HFF&
    If pct >= 0 Then
        r = r + (255 - r) * pct: g = g + (255 - g) * pct: b = b + (255 - b) * pct
    Else
        r = r * (1 + pct): g = g * (1 + pct): b = b * (1 + pct)
    End If
    Shade = RGB(r, g, b)
End Function

Private Function UsableField(fld As DAO.Field) As Boolean
    Select Case fld.Type
        Case 1, 2, 3, 4, 5, 6, 7, 8, 10, 12, 16, 20
            UsableField = True       ' 是否/數字/貨幣/日期/文字/長文字
        Case Else
            UsableField = False      ' OLE、附件、多值、GUID 等略過
    End Select
End Function

Private Function UsableNames(tdf As DAO.TableDef) As Collection
    Dim c As New Collection, fld As DAO.Field
    For Each fld In tdf.Fields
        If UsableField(fld) Then c.Add fld.Name
    Next
    Set UsableNames = c
End Function

Private Function FieldCaption(fld As DAO.Field) As String
    Dim s As String
    s = PropStr(fld, "Caption")
    If Len(s) = 0 Then s = fld.Name
    FieldCaption = Replace(Replace(s, """", "'"), "`", "'")
End Function

Private Function FindPK(tdf As DAO.TableDef) As String
    Dim idx As DAO.Index
    For Each idx In tdf.Indexes
        If idx.Primary Then
            FindPK = idx.Fields(0).Name
            Exit Function
        End If
    Next
    FindPK = tdf.Fields(0).Name      ' 沒設主索引就用第一個欄位
End Function

Private Sub EnsureHdrFtr(frm As Form)
    If HasSection(frm, acHeader) Then Exit Sub
    On Error Resume Next
    DoCmd.SelectObject acForm, frm.Name
    On Error GoTo 0
    DoCmd.RunCommand acCmdFormHdrFtr
    If Not HasSection(frm, acHeader) Then
        Err.Raise vbObjectError + 513, , "無法開啟表單的「表單首/尾」區段。"
    End If
End Sub

Private Function HasSection(frm As Form, ByVal s As Integer) As Boolean
    Dim h As Long
    On Error Resume Next
    h = frm.Section(s).Height
    HasSection = (Err.Number = 0)
    Err.Clear
End Function

Private Sub SetProp(obj As Object, ByVal pname As String, ByVal v As Variant)
    On Error Resume Next
    obj.Properties(pname).Value = v
End Sub

Private Function PropVal(obj As Object, ByVal pname As String) As Variant
    On Error Resume Next
    PropVal = Null
    PropVal = obj.Properties(pname).Value
End Function

Private Function PropStr(obj As Object, ByVal pname As String) As String
    On Error Resume Next
    PropStr = ""
    PropStr = CStr(obj.Properties(pname).Value)
End Function

Private Function HasProp(obj As Object, ByVal pname As String) As Boolean
    Dim v As Variant
    On Error Resume Next
    v = obj.Properties(pname).Value
    HasProp = (Err.Number = 0)
    Err.Clear
End Function

Private Function ListTables(db As DAO.Database) As String
    Dim td As DAO.TableDef, s As String
    For Each td In db.TableDefs
        If (td.Attributes And dbSystemObject) = 0 And Left(td.Name, 4) <> "MSys" And Left(td.Name, 1) <> "~" Then
            s = s & "　．" & td.Name & vbCrLf
        End If
    Next
    If Len(s) > 700 Then s = Left(s, 700) & "..."
    ListTables = s
End Function

Private Function TableExists(db As DAO.Database, ByVal nm As String) As Boolean
    Dim td As DAO.TableDef
    On Error Resume Next
    Set td = db.TableDefs(nm)
    TableExists = (Err.Number = 0)
    Err.Clear
End Function

Private Function FormExists(ByVal nm As String) As Boolean
    Dim ao As AccessObject
    For Each ao In CurrentProject.AllForms
        If ao.Name = nm Then
            FormExists = True
            Exit Function
        End If
    Next
End Function

Private Sub CloseAllForms()
    Dim guard As Integer
    Do While Forms.Count > 0 And guard < 100
        DoCmd.Close acForm, Forms(0).Name, acSaveNo
        guard = guard + 1
    Loop
End Sub

Private Sub SetStartup(ByVal fname As String)
    Dim db As DAO.Database
    Set db = CurrentDb
    On Error Resume Next
    db.Properties("StartUpForm") = fname
    If Err.Number <> 0 Then
        Err.Clear
        db.Properties.Append db.CreateProperty("StartUpForm", dbText, fname)
    End If
End Sub
