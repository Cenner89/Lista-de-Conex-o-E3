Attribute VB_Name = "Módulo1"
Option Explicit

' =====================================================================================
' E3 -> EXCEL | LISTA DE CONEXÕES por MÓDULO (LOCALIZAÇÃO)
'
' NOVO (cores vindas da sua tabela):
' - A cor do preenchimento E a cor da fonte são lidas da CÉLULA da coluna "COR"
'   na tabela de classificação (aba DADOS DO PROJETO).
' - Removeu mapeamento de cores hardcoded do VBA.
'
Private Const UX_BTN_CLEAR_NAME As String = "btnLimparAbasGeradas"
' FIX (seu problema do ETHERNET indo p/ NÃO CADASTRADOS):
' - Bitola vazia agora é permitida para algumas cores (ex.: ETHERNET).
'   Edite a função IsBitolaOptionalColor para incluir outras, se quiser.
' =====================================================================================

' ======= Objetos E3 (late-binding) =======
Private App As Object
Private Job As Object
Private prj As Object
Private Con As Object
Private Device As Object
Private Pin As Object
Private Sht As Object

' ======= Abas especiais =======
Private Const SHEET_BETWEEN As String = "Entre Módulos"
Private Const SHEET_NOLOC As String = "Sem Localização"
Private Const SHEET_NAOCAD As String = "NÃO CADASTRADOS"

' ======= Aba UX / Dados =======
Private Const DATA_SHEET_1 As String = "DADOS DO PROJETO"
Private Const DATA_SHEET_2 As String = "DADOS DE PROJETO"
Private Const UX_BTN_NAME As String = "btnGerarAtualizarTabela"

' ======= Layout =======
Private Const HEADER_TITLE_ROW As Long = 1
Private Const HEADER_INFO_START_ROW As Long = 4
Private Const TABLE_HEADER_ROW As Long = 11
Private Const FIRST_DATA_ROW As Long = 12

' ======= Dados do projeto =======
Private ProjLabels(1 To 6) As String
Private ProjValues(1 To 6) As String

' ======= Ignorar páginas (Collection de Array(inicio,fim)) =======
Private IgnoreRanges As Collection

' ======= Ignorar sinais =======
Private IgnoreSignals As Object  ' dict: sigNorm -> 1

' ======= Classificação (carregada 1x e indexada 1x) =======
Private CableClass As Object                    ' dict: key -> Array(cor, bitola)
Private ClassSymKeys() As String
Private ClassSymCor() As String
Private ClassSymBitola() As String
Private ClassSymCount As Long

Private ClassTokKeys() As String
Private ClassTokCor() As String
Private ClassTokBitola() As String
Private ClassTokCount As Long

Private CableClassCache As Object               ' cache: sigNorm -> Array(cor, bitola)

' ======= Estilos de cor vindos da sua tabela (COR) =======
' ColorStyles("ETHERNET") = Array(fillPattern, fillColor, fontColor)
Private ColorStyles As Object

' =====================================================================================
' EXPORTAÇÃO PRINCIPAL
' =====================================================================================
Public Sub ExportarListaConexoes_PorModulo()

    Dim ids As Variant, pinIds As Variant
    Dim cnt As Long, i As Long, pcnt As Long

    Dim sheetOrder As Object
    Dim buckets As Object
    Dim modName As String

    Dim pinA As Long, pinB As Long
    Dim fromLoc As String, toLoc As String
    Dim fromDev As String, toDev As String

    Dim fromPinLabel As String, toPinLabel As String
    Dim sig As String, sigKey As String

    Dim cor As String, bitola As String
    Dim folhaNome As String, grid As String
    Dim xA As Double, yA As Double, xB As Double, yB As Double
    Dim vGridA As Variant, vGridB As Variant
    Dim sheetIdA As Long, sheetIdB As Long
    Dim sheetId As Long, sheetIdx As Long
    Dim pageNum As Long
    Dim hasIgnore As Boolean
    Dim hasIgnoreSig As Boolean

    Dim baseKey As String, keyIda As String, keyVolta As String
    Dim isNaoCad As Boolean
    Dim obsLoc As String

    Dim moduleList As Collection
    Dim ws As Worksheet
    Dim dataWs As Worksheet

    Dim metricProcessed As Long
    Dim metricIgnoredPage As Long
    Dim metricIgnoredSignal As Long
    Dim metricNaoCadRows As Long

    ' ======= salvar estados do Excel =======
    Dim prevCalc As XlCalculation
    Dim prevEvents As Boolean, prevScreen As Boolean, prevAlerts As Boolean
    Dim prevStatusBar As Variant

    prevCalc = Application.Calculation
    prevEvents = Application.EnableEvents
    prevScreen = Application.ScreenUpdating
    prevAlerts = Application.DisplayAlerts
    prevStatusBar = Application.StatusBar

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Set dataWs = GetDataSheet()
    Application.StatusBar = "Exportando conexões..."

    On Error GoTo SafeExit

    ' 0) Garantir aba UX / Dados e botão
    EnsureUXSheet

    ' 1) Conectar no E3
    Set App = ConnectToE3()
    If App Is Nothing Then
        MsgBox "Nenhuma instância do E3 encontrada/selecionada.", vbExclamation
        GoTo SafeExit
    End If

    Set Job = App.CreateJobObject
    Set prj = GetProjectObject(App, Job)
    If prj Is Nothing Then
        MsgBox "Não consegui obter o objeto de projeto (prj).", vbExclamation
        GoTo SafeExit
    End If

    Set Con = Job.CreateConnectionObject
    Set Device = Job.CreateDeviceObject
    Set Pin = Job.CreatePinObject
    Set Sht = Job.CreateSheetObject

    If SafeGetLong(prj, "GetId") = 0 Then
        MsgBox "Nenhum projeto aberto no E3 (GetId = 0).", vbExclamation
        GoTo SafeExit
    End If

    ' 2) Ler dados do projeto + classificação + ranges a ignorar + sinais a ignorar
    LoadProjectHeaderData

    Set ColorStyles = CreateObject("Scripting.Dictionary")
    ColorStyles.CompareMode = vbTextCompare

    Set CableClass = LoadCableClassification() ' <- também registra estilos de cor (fill+font) em ColorStyles
    BuildCableClassIndex CableClass
    Set CableClassCache = CreateObject("Scripting.Dictionary")
    CableClassCache.CompareMode = vbTextCompare

    Set IgnoreRanges = LoadIgnorePageRanges()
    hasIgnore = (Not IgnoreRanges Is Nothing And IgnoreRanges.Count > 0)

    Set IgnoreSignals = LoadIgnoreSignals()
    hasIgnoreSig = (Not IgnoreSignals Is Nothing And IgnoreSignals.Count > 0)

    ' 3) Ordem das folhas (para prioridade Página)
    Set sheetOrder = BuildSheetOrderMap(prj, Job)

    ' 4) Limpar abas antigas geradas
    CleanupGeneratedSheets

    ' 5) Buckets
    Set buckets = CreateObject("Scripting.Dictionary")

    ' 6) Conexões
    cnt = GetConnectionIdsCompat(prj, Job, ids)
    If cnt <= 0 Then
        MsgBox "Não encontrei conexões no projeto (GetConnectionIds retornou 0).", vbInformation
        GoTo SafeExit
    End If

    ' 7) Loop conexões
    For i = 1 To cnt

        If (i Mod 300) = 0 Then Application.StatusBar = "Exportando... " & i & " / " & cnt

        Con.SetId ids(i)

        pcnt = Con.GetPinIds(pinIds)
        If pcnt < 2 Then GoTo NextConn

        pinA = CLng(pinIds(1))
        pinB = CLng(pinIds(2))

                If IgnoreSignals.Exists(sigKey) Then
                    metricIgnoredSignal = metricIgnoredSignal + 1
                    GoTo NextConn
                End If
                If ShouldIgnorePage(pageNum, IgnoreRanges) Then
                    metricIgnoredPage = metricIgnoredPage + 1
                    GoTo NextConn
                End If
            metricNaoCadRows = metricNaoCadRows + 1
            metricNaoCadRows = metricNaoCadRows + 1
        metricProcessed = metricProcessed + 1

    UpdateExecutionMetricsUX dataWs, metricProcessed, metricIgnoredPage, metricIgnoredSignal, metricNaoCadRows, moduleList.Count

Public Sub LimparAbasGeradas()
    On Error GoTo Fim
    CleanupGeneratedSheets
    MsgBox "Abas geradas removidas com sucesso.", vbInformation
Fim:
End Sub

    EnsureUXStatsArea ws
        GetDeviceInfoFromPin pinB, toDev, toLoc
        modName = ResolveModuleSheet(fromLoc, toLoc)
        obsLoc = ConnLocationText(fromLoc, toLoc)

        ' lê tudo do pin em 1 SetId por pin
        ReadPinBasics pinA, fromPinLabel, sig, sheetIdA, xA, yA, vGridA
        ReadPinBasics pinB, toPinLabel, vbNullString, sheetIdB, xB, yB, vGridB

        ' signal preferindo o pinA; fallback no Con
        If Len(Trim$(sig)) = 0 Then
            On Error Resume Next
            sig = Con.GetTranslatedSignalName
            If Len(sig) = 0 Then sig = Con.GetSignalName
            On Error GoTo 0
        End If
        sigKey = NormalizeSignal(sig)

        ' ignora sinais cadastrados
        If hasIgnoreSig Then
            If Len(sigKey) > 0 Then
                If IgnoreSignals.Exists(sigKey) Then GoTo NextConn
            End If
        End If

        ' folha/grid/pos: tenta A, senão B
        sheetId = sheetIdA
        grid = CStr(vGridA)
        If sheetId = 0 Then
            sheetId = sheetIdB
            grid = CStr(vGridB)
            xA = xB: yA = yB
        End If

        folhaNome = vbNullString
        sheetIdx = 999999

        If sheetId <> 0 Then
            If sheetOrder.Exists(CStr(sheetId)) Then sheetIdx = CLng(sheetOrder(CStr(sheetId)))
            On Error Resume Next
            Sht.SetId sheetId
            folhaNome = Sht.GetAssignment & Sht.GetLocation & Sht.GetName
            On Error GoTo 0
        End If

        ' Ignorar páginas configuradas
        If hasIgnore Then
            pageNum = ExtractFirstNumberFast(folhaNome)
            If pageNum > 0 Then
                If ShouldIgnorePage(pageNum, IgnoreRanges) Then GoTo NextConn
            End If
        End If

        ' Classificação (Cor / Bitola)
        ResolveCableClassFast sigKey, cor, bitola

        ' ===== FIX: regra de "não cadastrado" (bitola vazia pode ser OK p/ certas cores) =====
        Dim corUp As String, bitUp As String
        corUp = NormalizeSignal(cor)
        bitUp = NormalizeSignal(bitola)

        Dim bitolaVaziaOK As Boolean
        bitolaVaziaOK = (Len(Trim$(bitUp)) = 0 And IsBitolaOptionalColor(corUp))

        isNaoCad = _
            IsNaoCadastradoToken(corUp) Or IsNaoCadastradoToken(bitUp) Or _
            IsConflitoToken(corUp) Or IsConflitoToken(bitUp) Or _
            (Len(Trim$(corUp)) = 0) Or _
            ((Len(Trim$(bitUp)) = 0) And Not bitolaVaziaOK)

        ' chave de ordenação
        baseKey = _
            PadNum(sheetIdx, 6) & "|" & _
            folhaNome & "|" & _
            PadRight(sigKey, 50) & "|" & _
            PadRight(fromDev & "." & fromPinLabel & ":" & toDev & "." & toPinLabel, 120) & "|" & _
            PadRight(grid, 20) & "|" & _
            Format$(CLng(xA), "0000000000") & "|" & _
            Format$(CLng(yA), "0000000000") & "|" & _
            PadNum(i, 8) & "|"

        ' IDA
        keyIda = baseKey & "0"
        BucketAdd buckets, modName, MakeRow(0, folhaNome, grid, fromDev & "." & fromPinLabel & ":" & toDev & "." & toPinLabel, corUp, bitUp, sig), keyIda
        If isNaoCad Then
            Dim rowNC1 As Variant
            rowNC1 = MakeRow(0, folhaNome, grid, fromDev & "." & fromPinLabel & ":" & toDev & "." & toPinLabel, corUp, bitUp, sig)
            rowNC1(8) = obsLoc
            BucketAdd buckets, SHEET_NAOCAD, rowNC1, keyIda
        End If

        ' VOLTA
        keyVolta = baseKey & "1"
        BucketAdd buckets, modName, MakeRow(0, folhaNome, grid, toDev & "." & toPinLabel & ":" & fromDev & "." & fromPinLabel, corUp, bitUp, sig), keyVolta
        If isNaoCad Then
            Dim rowNC2 As Variant
            rowNC2 = MakeRow(0, folhaNome, grid, toDev & "." & toPinLabel & ":" & fromDev & "." & fromPinLabel, corUp, bitUp, sig)
            rowNC2(8) = obsLoc
            BucketAdd buckets, SHEET_NAOCAD, rowNC2, keyVolta
        End If

NextConn:
    Next i

    ' 8) Lista de abas ordenada
    Set moduleList = BuildOrderedModuleList(buckets)

    ' 9) Render
    Dim m As Variant
    For Each m In moduleList
        Set ws = GetOrCreateSheet(CStr(m))
        RenderModuleSheet ws, CStr(m), buckets(CStr(m))
    Next m

    ' 10) Reordenar abas
    ReorderWorkbookSheets moduleList

    MsgBox "Concluído! Abas geradas: " & moduleList.Count, vbInformation

SafeExit:
    Application.StatusBar = prevStatusBar
    Application.DisplayAlerts = prevAlerts
    Application.ScreenUpdating = prevScreen
    Application.EnableEvents = prevEvents
    Application.Calculation = prevCalc

    Set IgnoreSignals = Nothing
    Set CableClassCache = Nothing
    Set IgnoreRanges = Nothing
    Set CableClass = Nothing
    Set ColorStyles = Nothing

    Set Sht = Nothing
    Set Pin = Nothing
    Set Device = Nothing
    Set Con = Nothing
    Set prj = Nothing
    Set Job = Nothing
    Set App = Nothing
End Sub

' =====================================================================================
' REGRAS DE "BITOLA OPCIONAL" (EDITÁVEL)
' =====================================================================================
Private Function IsBitolaOptionalColor(ByVal corText As String) As Boolean
    corText = NormalizeSignal(corText)

    Select Case corText
        Case "ETHERNET"
            IsBitolaOptionalColor = True
        ' Se quiser outras cores sem bitola, adicione aqui:
        'Case "FIBRA"
        '    IsBitolaOptionalColor = True
        Case Else
            IsBitolaOptionalColor = False
    End Select
End Function

Private Function IsNaoCadastradoToken(ByVal s As String) As Boolean
    s = NormalizeSignal(s)
    IsNaoCadastradoToken = (s = "NÃO CADASTRADO" Or s = "NAO CADASTRADO")
End Function

Private Function IsConflitoToken(ByVal s As String) As Boolean
    s = NormalizeSignal(s)
    IsConflitoToken = (s = "CONFLITO")
End Function

' =====================================================================================
' ABA UX (DADOS DO PROJETO) + BOTÃO
' =====================================================================================
Private Sub EnsureUXSheet()
    Dim ws As Worksheet
    Set ws = GetDataSheet()

    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = DATA_SHEET_1
    End If

    Dim isEmpty As Boolean
    isEmpty = (Application.WorksheetFunction.CountA(ws.Cells) = 0)

    If isEmpty Then
        BuildUXLayout ws
    End If

    EnsureUXButton ws
End Sub

Private Sub BuildUXLayout(ByVal ws As Worksheet)
    ws.Cells.Clear

    ' largura base
    ws.Columns("A").ColumnWidth = 2
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 35
    ws.Columns("D").ColumnWidth = 14
    ws.Columns("E").ColumnWidth = 14
    ws.Columns("F").ColumnWidth = 12
    ws.Columns("G").ColumnWidth = 14
    ws.Columns("H").ColumnWidth = 14
    ws.Columns("I").ColumnWidth = 3
    ws.Columns("J").ColumnWidth = 12
    ws.Columns("K").ColumnWidth = 14
    ws.Columns("L").ColumnWidth = 10
    ws.Columns("M").ColumnWidth = 10
    ws.Columns("N").ColumnWidth = 6
    ws.Columns("O").ColumnWidth = 18

    ' labels projeto (B1:B6) e valores (C1:C6)
    ws.Range("B1").Value = "CONTRATO:"
    ws.Range("B2").Value = "EMPREEND.:"
    ws.Range("B3").Value = "TAG:"
    ws.Range("B4").Value = "TIPO:"
    ws.Range("B5").Value = "CLIENTE:"
    ws.Range("B6").Value = "N°(D):"

    With ws.Range("B1:B6")
        .Font.Bold = True
        .HorizontalAlignment = xlRight
        .VerticalAlignment = xlCenter
    End With
    ws.Range("C1:C6").HorizontalAlignment = xlLeft

    ' Título classificação
    With ws.Range("B8:H8")
        .Merge
        .Value = "TABELA DE CLASSIFICAÇÃO DOS CABOS"
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' Cabeçalho classificação (linha 9)
    ws.Range("B9").Value = "N."
    ws.Range("C9").Value = "SINAL (Op. 1)"
    ws.Range("D9").Value = "SINAL (Op. 2)"
    ws.Range("E9").Value = "SINAL (Op. 3)"
    ws.Range("F9").Value = "COR"
    ws.Range("G9").Value = "SEÇÃO/BITOLA"
    ws.Range("H9").Value = "TIPO"

    With ws.Range("B9:H9")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' Páginas a ignorar (K8:M8)
    With ws.Range("K8:M8")
        .Merge
        .Value = "PÁGINAS À IGNORAR"
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ws.Range("K9").Value = "INTERVALO"

    EnsureUXStatsArea ws
End Sub

Private Sub EnsureUXStatsArea(ByVal ws As Worksheet)
    ws.Range("L1").Value = "LTIMA EXECUO"
    ws.Range("L2").Value = "Data/Hora"
    ws.Range("L3").Value = "Conexes"
    ws.Range("L4").Value = "Ign. Pgina"
    ws.Range("L5").Value = "Ign. Sinal"
    ws.Range("L6").Value = "No Cad."
    ws.Range("L7").Value = "Abas Geradas"

    With ws.Range("L1:M1")
        .Merge
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    With ws.Range("L2:L7")
        .Font.Bold = True
        .HorizontalAlignment = xlRight
    End With

    With ws.Range("M2:M7")
        .HorizontalAlignment = xlLeft
    End With
End Sub

Private Sub UpdateExecutionMetricsUX(ByVal ws As Worksheet, ByVal processed As Long, ByVal ignoredPage As Long, ByVal ignoredSignal As Long, ByVal naoCadRows As Long, ByVal generatedSheets As Long)
    If ws Is Nothing Then Exit Sub

    EnsureUXStatsArea ws
    ws.Range("M2").Value = Format$(Now, "dd/mm/yyyy hh:nn:ss")
    ws.Range("M3").Value = processed
    ws.Range("M4").Value = ignoredPage
    ws.Range("M5").Value = ignoredSignal
    ws.Range("M6").Value = naoCadRows
    ws.Range("M7").Value = generatedSheets

    Dim r2 As Range
    Set r2 = ws.Range("I6:K7")

    Dim shpClear As Shape
    On Error Resume Next
    Set shpClear = ws.Shapes(UX_BTN_CLEAR_NAME)
    On Error GoTo 0

    If shpClear Is Nothing Then
        Set shpClear = ws.Shapes.AddShape(1, r2.Left, r2.Top, r2.Width, r2.Height)
        shpClear.Name = UX_BTN_CLEAR_NAME
    Else
        shpClear.Left = r2.Left
        shpClear.Top = r2.Top
        shpClear.Width = r2.Width
        shpClear.Height = r2.Height
    End If

    With shpClear
        .OnAction = "'" & ThisWorkbook.Name & "'!LimparAbasGeradas"
        .TextFrame.Characters.Text = "LIMPAR ABAS" & vbCrLf & "GERADAS"
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        .TextFrame.VerticalAlignment = xlVAlignCenter

        On Error Resume Next
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Font.Size = 11
        .TextFrame.Characters.Font.Color = RGB(255, 255, 255)
        On Error GoTo 0

        .fill.Visible = msoTrue
        .fill.ForeColor.RGB = RGB(192, 80, 77)
        .Line.Visible = msoFalse
    End With
    ws.Range("L9").Value = "INÍCIO"
    ws.Range("M9").Value = "FIM"
    With ws.Range("K9:M9")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ' Sinais a ignorar (N8:O8)
    With ws.Range("N8:O8")
        .Merge
        .Value = "SINAIS À IGNORAR"
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With

    ws.Range("N9").Value = "N."
    ws.Range("O9").Value = "SINAL"
    With ws.Range("N9:O9")
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
    End With
End Sub

Private Sub EnsureUXButton(ByVal ws As Worksheet)
    Dim r As Range
    Set r = ws.Range("I2:K5")

    Dim shp As Shape
    On Error Resume Next
    Set shp = ws.Shapes(UX_BTN_NAME)
    On Error GoTo 0

    If shp Is Nothing Then
        Set shp = ws.Shapes.AddShape(9, r.Left, r.Top, r.Width, r.Height) ' oval
        shp.Name = UX_BTN_NAME
    Else
        shp.Left = r.Left
        shp.Top = r.Top
        shp.Width = r.Width
        shp.Height = r.Height
    End If

    With shp
        .OnAction = "'" & ThisWorkbook.Name & "'!ExportarListaConexoes_PorModulo"
        .TextFrame.Characters.Text = "GERAR/ATUALIZAR" & vbCrLf & "TABELA"
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        .TextFrame.VerticalAlignment = xlVAlignCenter

        On Error Resume Next
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.Characters.Font.Size = 14
        .TextFrame.Characters.Font.Color = RGB(255, 255, 255)
        On Error GoTo 0

        .fill.Visible = msoTrue
        .fill.ForeColor.RGB = RGB(112, 173, 71)
        .Line.Visible = msoFalse
    End With
End Sub

' =====================================================================================
' RENDERIZA UMA ABA
' =====================================================================================
Private Sub RenderModuleSheet(ByVal ws As Worksheet, ByVal moduleName As String, ByVal bucket As Object)

    Dim rowsCol As Collection, keysCol As Collection
    Dim n As Long, r As Long, c As Long
    Dim data() As Variant, keys() As String

    Dim colCount As Long: colCount = 8
    Set rowsCol = bucket("Rows")
    Set keysCol = bucket("Keys")
    n = rowsCol.Count
    If n = 0 Then Exit Sub

    ws.Cells.Clear

    Dim lightGreen As Long
    lightGreen = RGB(183, 222, 136)

    ' ---------- CABEÇALHO ----------
    With ws.Range(ws.Cells(HEADER_TITLE_ROW, 1), ws.Cells(HEADER_TITLE_ROW, colCount))
        .Merge
        .Value = "LISTA DE CONEXÕES"
        .Font.Bold = True
        .Font.Size = 16
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = lightGreen
    End With

    With ws.Range(ws.Cells(HEADER_TITLE_ROW + 1, 1), ws.Cells(HEADER_TITLE_ROW + 1, colCount))
        .Merge
        .Value = "LOCALIZAÇÃO: " & moduleName
        .Font.Bold = True
        .Font.Size = 12
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = lightGreen
    End With

    With ws.Range(ws.Cells(HEADER_TITLE_ROW + 2, 1), ws.Cells(HEADER_TITLE_ROW + 2, colCount))
        .Merge
        .Value = "GERADO EM: " & Format$(Now, "dd/mm/yyyy hh:nn")
        .Font.Size = 11
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = lightGreen
    End With

    ' ---------- DADOS DO PROJETO ----------
    Dim row0 As Long: row0 = HEADER_INFO_START_ROW

    ws.Cells(row0 + 0, "B").Value = ProjLabels(1): ws.Cells(row0 + 0, "C").Value = ProjValues(1)
    ws.Cells(row0 + 1, "B").Value = ProjLabels(2): ws.Cells(row0 + 1, "C").Value = ProjValues(2)
    ws.Cells(row0 + 2, "B").Value = ProjLabels(3): ws.Cells(row0 + 2, "C").Value = ProjValues(3)
    ws.Cells(row0 + 3, "B").Value = ProjLabels(4): ws.Cells(row0 + 3, "C").Value = ProjValues(4)
    ws.Cells(row0 + 4, "B").Value = ProjLabels(5): ws.Cells(row0 + 4, "C").Value = ProjValues(5)
    ws.Cells(row0 + 5, "B").Value = ProjLabels(6): ws.Cells(row0 + 5, "C").Value = ProjValues(6)

    ws.Range("B" & row0 & ":B" & (row0 + 5)).Font.Bold = True
    ws.Range("B" & row0 & ":B" & (row0 + 5)).HorizontalAlignment = xlRight
    ws.Range("C" & row0 & ":C" & (row0 + 5)).HorizontalAlignment = xlLeft
    ws.Range("B" & row0 & ":C" & (row0 + 5)).VerticalAlignment = xlCenter
    ws.Range(ws.Cells(row0, 2), ws.Cells(row0 + 5, 3)).Interior.Pattern = xlNone

    ' ---------- TABELA ----------
    Dim headers As Variant
    headers = Array("Nº", "Folha", "Grid", "DE-PARA", "Cor", "Seção/Bitola", "Signal", "Observações")

    For c = 1 To colCount
        ws.Cells(TABLE_HEADER_ROW, c).Value = headers(c - 1)
    Next c

    With ws.Range(ws.Cells(TABLE_HEADER_ROW, 1), ws.Cells(TABLE_HEADER_ROW, colCount))
        .Font.Bold = True
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .Interior.Color = lightGreen
    End With

    ReDim data(1 To n, 1 To colCount)
    ReDim keys(1 To n)

    For r = 1 To n
        Dim oneRow As Variant
        oneRow = rowsCol(r)
        For c = 1 To colCount
            data(r, c) = oneRow(c)
        Next c
        keys(r) = CStr(keysCol(r))
    Next r

    QuickSortByKey data, keys, 1, n, colCount
    ws.Range(ws.Cells(FIRST_DATA_ROW, 1), ws.Cells(FIRST_DATA_ROW + n - 1, colCount)).Value = data

    ' Numeração + mesclar pares
    Application.DisplayAlerts = False
    Dim pairNum As Long: pairNum = 0
    Dim lastRow As Long: lastRow = FIRST_DATA_ROW + n - 1

    For r = FIRST_DATA_ROW To lastRow Step 2
        If r + 1 > lastRow Then Exit For
        pairNum = pairNum + 1
        ws.Cells(r, 1).Value = pairNum
        ws.Cells(r + 1, 1).Value = pairNum
        With ws.Range(ws.Cells(r, 1), ws.Cells(r + 1, 1))
            .Merge
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
    Next r
    Application.DisplayAlerts = True

    ws.Range(ws.Cells(TABLE_HEADER_ROW, 1), ws.Cells(lastRow, colCount)).HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(TABLE_HEADER_ROW, 1), ws.Cells(lastRow, colCount)).VerticalAlignment = xlCenter

    ws.Range(ws.Cells(TABLE_HEADER_ROW, 1), ws.Cells(TABLE_HEADER_ROW, colCount)).AutoFilter

    ApplyCableColorConditionalFormatting ws, FIRST_DATA_ROW, lastRow, 5

    ApplyHeaderFrameBorders ws.Range(ws.Cells(1, 1), ws.Cells(TABLE_HEADER_ROW - 1, colCount))
    ApplyTableBorders ws.Range(ws.Cells(TABLE_HEADER_ROW, 1), ws.Cells(lastRow, colCount))
    ApplyPairSeparatorBorders ws, FIRST_DATA_ROW, lastRow, colCount

    Dim rngFit As Range
    Set rngFit = ws.Range(ws.Cells(TABLE_HEADER_ROW, 2), ws.Cells(lastRow, colCount))
    rngFit.Columns.AutoFit

    ws.Columns("A").ColumnWidth = 6
    ws.Columns("B").ColumnWidth = 6
    ws.Columns("C").ColumnWidth = 8
    ws.Columns(colCount).ColumnWidth = 16

End Sub

' =====================================================================================
' FORMATAÇÃO CONDICIONAL (fill + font vindo da sua tabela)
' =====================================================================================
Private Sub ApplyCableColorConditionalFormatting(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long, ByVal colCor As Long)
    Dim rng As Range
    Set rng = ws.Range(ws.Cells(r1, colCor), ws.Cells(r2, colCor))

    On Error Resume Next
    rng.FormatConditions.Delete
    On Error GoTo 0

    If ColorStyles Is Nothing Then Exit Sub
    If ColorStyles.Count = 0 Then Exit Sub

    Dim k As Variant, arr As Variant
    For Each k In ColorStyles.keys
        arr = ColorStyles(k)

        Dim keyText As String
        keyText = CStr(k)
        If Len(keyText) = 0 Then GoTo NextK

        keyText = Replace(keyText, """", """""") ' segurança p/ fórmula

        With rng.FormatConditions.Add(Type:=xlCellValue, Operator:=xlEqual, Formula1:="=""" & keyText & """")
            Dim p As Long, fill As Long, fnt As Long
            p = CLng(arr(0))
            fill = CLng(arr(1))
            fnt = CLng(arr(2))

            On Error Resume Next
            If p = xlNone Or p = 0 Or p = -4142 Then
                .Interior.Pattern = xlNone
            Else
                .Interior.Pattern = xlSolid
                .Interior.Color = fill
            End If

            .Font.Color = fnt
            On Error GoTo 0
        End With

NextK:
    Next k
End Sub

Private Sub RegisterColorStyle(ByVal colorText As String, ByVal colorCell As Range)
    If ColorStyles Is Nothing Then Exit Sub

    colorText = NormalizeSignal(colorText)
    If Len(colorText) = 0 Then Exit Sub

    Dim p As Long, fill As Long, fnt As Long
    On Error Resume Next
    p = colorCell.Interior.Pattern
    fill = colorCell.Interior.Color
    fnt = colorCell.Font.Color
    On Error GoTo 0

    ColorStyles(colorText) = Array(p, fill, fnt)
End Sub

Private Sub ApplyTableBorders(ByVal rng As Range)
    rng.Borders.LineStyle = xlNone
    With rng.Borders(xlInsideHorizontal): .LineStyle = xlContinuous: .Weight = xlThin: End With
    With rng.Borders(xlInsideVertical): .LineStyle = xlContinuous: .Weight = xlThin: End With
    With rng.Borders(xlEdgeLeft): .LineStyle = xlContinuous: .Weight = xlThick: End With
    With rng.Borders(xlEdgeTop): .LineStyle = xlContinuous: .Weight = xlThick: End With
    With rng.Borders(xlEdgeRight): .LineStyle = xlContinuous: .Weight = xlThick: End With
    With rng.Borders(xlEdgeBottom): .LineStyle = xlContinuous: .Weight = xlThick: End With
End Sub

Private Sub ApplyHeaderFrameBorders(ByVal rng As Range)
    rng.Borders.LineStyle = xlNone
    With rng.Borders(xlEdgeLeft): .LineStyle = xlContinuous: .Weight = xlThick: End With
    With rng.Borders(xlEdgeTop): .LineStyle = xlContinuous: .Weight = xlThick: End With
    With rng.Borders(xlEdgeRight): .LineStyle = xlContinuous: .Weight = xlThick: End With
    With rng.Borders(xlEdgeBottom): .LineStyle = xlContinuous: .Weight = xlThick: End With
End Sub

Private Sub ApplyPairSeparatorBorders(ByVal ws As Worksheet, ByVal firstDataRow As Long, ByVal lastRow As Long, ByVal colCount As Long)
    Dim r As Long
    For r = firstDataRow + 1 To lastRow Step 2
        With ws.Range(ws.Cells(r, 1), ws.Cells(r, colCount)).Borders(xlEdgeBottom)
            .LineStyle = xlDouble
        End With
    Next r
End Sub

' =====================================================================================
' CLASSIFICAÇÃO (pré-índice + cache)
' =====================================================================================
Private Sub BuildCableClassIndex(ByVal classDict As Object)
    ClassSymCount = 0
    ClassTokCount = 0
    Erase ClassSymKeys: Erase ClassSymCor: Erase ClassSymBitola
    Erase ClassTokKeys: Erase ClassTokCor: Erase ClassTokBitola

    If classDict Is Nothing Then Exit Sub
    If classDict.Count = 0 Then Exit Sub

    Dim k As Variant, keyStr As String
    For Each k In classDict.keys
        keyStr = CStr(k)
        If Len(keyStr) = 0 Then GoTo NextK

        If IsPureAlphaNum(keyStr) Then
            PushTok keyStr, CStr(classDict(k)(0)), CStr(classDict(k)(1))
        Else
            PushSym keyStr, CStr(classDict(k)(0)), CStr(classDict(k)(1))
        End If
NextK:
    Next k
End Sub

Private Sub ResolveCableClassFast(ByVal sigNorm As String, ByRef cor As String, ByRef bitola As String)

    cor = "NÃO CADASTRADO"
    bitola = "NÃO CADASTRADO"

    sigNorm = NormalizeSignal(sigNorm)
    If Len(sigNorm) = 0 Then Exit Sub

    If Not CableClassCache Is Nothing Then
        If CableClassCache.Exists(sigNorm) Then
            Dim cached As Variant
            cached = CableClassCache(sigNorm)
            cor = CStr(cached(0))
            bitola = CStr(cached(1))
            Exit Sub
        End If
    End If

    Dim found As Boolean
    Dim firstCor As String, firstBit As String
    Dim hits As Long
    Dim symbolHit As Boolean

    found = False: hits = 0: symbolHit = False
    firstCor = vbNullString: firstBit = vbNullString

    Dim i As Long

    If ClassSymCount > 0 Then
        For i = 1 To ClassSymCount
            If InStr(1, sigNorm, ClassSymKeys(i), vbTextCompare) > 0 Then
                symbolHit = True
                hits = hits + 1

                If Not found Then
                    found = True
                    firstCor = ClassSymCor(i)
                    firstBit = ClassSymBitola(i)
                Else
                    If (ClassSymCor(i) <> firstCor) Or (ClassSymBitola(i) <> firstBit) Then
                        cor = "CONFLITO": bitola = "CONFLITO"
                        GoTo CacheAndExit
                    End If
                End If

                If hits > 2 Then
                    cor = "CONFLITO": bitola = "CONFLITO"
                    GoTo CacheAndExit
                End If
            End If
        Next i
    End If

    If Not symbolHit Then
        If ClassTokCount > 0 Then
            Dim tokens As Object
            Set tokens = TokenSetFast(sigNorm)

            For i = 1 To ClassTokCount
                If tokens.Exists(ClassTokKeys(i)) Then
                    hits = hits + 1
                    If Not found Then
                        found = True
                        firstCor = ClassTokCor(i)
                        firstBit = ClassTokBitola(i)
                    Else
                        If (ClassTokCor(i) <> firstCor) Or (ClassTokBitola(i) <> firstBit) Then
                            cor = "CONFLITO": bitola = "CONFLITO"
                            GoTo CacheAndExit
                        End If
                    End If

                    If hits > 2 Then
                        cor = "CONFLITO": bitola = "CONFLITO"
                        GoTo CacheAndExit
                    End If
                End If
            Next i
        End If
    End If

    If found Then
        cor = firstCor
        bitola = firstBit
    End If

CacheAndExit:
    If Not CableClassCache Is Nothing Then
        CableClassCache(sigNorm) = Array(cor, bitola)
    End If
End Sub

Private Function TokenSetFast(ByVal s As String) As Object
    Dim d As Object: Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare

    Dim i As Long, ch As Integer, cur As String
    cur = vbNullString

    s = UCase$(s)

    For i = 1 To Len(s)
        ch = Asc(Mid$(s, i, 1))
        If (ch >= 48 And ch <= 57) Or (ch >= 65 And ch <= 90) Then
            cur = cur & Chr$(ch)
        Else
            If Len(cur) > 0 Then
                If Not d.Exists(cur) Then d.Add cur, 1
                cur = vbNullString
            End If
        End If
    Next i

    If Len(cur) > 0 Then
        If Not d.Exists(cur) Then d.Add cur, 1
    End If

    Set TokenSetFast = d
End Function

Private Function IsPureAlphaNum(ByVal s As String) As Boolean
    Dim i As Long, ch As Integer
    s = UCase$(s)
    If Len(s) = 0 Then IsPureAlphaNum = False: Exit Function

    For i = 1 To Len(s)
        ch = Asc(Mid$(s, i, 1))
        If Not ((ch >= 48 And ch <= 57) Or (ch >= 65 And ch <= 90)) Then
            IsPureAlphaNum = False
            Exit Function
        End If
    Next i

    IsPureAlphaNum = True
End Function

Private Sub PushSym(ByVal keyStr As String, ByVal cor As String, ByVal bitola As String)
    ClassSymCount = ClassSymCount + 1
    ReDim Preserve ClassSymKeys(1 To ClassSymCount)
    ReDim Preserve ClassSymCor(1 To ClassSymCount)
    ReDim Preserve ClassSymBitola(1 To ClassSymCount)
    ClassSymKeys(ClassSymCount) = NormalizeSignal(keyStr)
    ClassSymCor(ClassSymCount) = NormalizeSignal(cor)
    ClassSymBitola(ClassSymCount) = bitola
End Sub

Private Sub PushTok(ByVal keyStr As String, ByVal cor As String, ByVal bitola As String)
    ClassTokCount = ClassTokCount + 1
    ReDim Preserve ClassTokKeys(1 To ClassTokCount)
    ReDim Preserve ClassTokCor(1 To ClassTokCount)
    ReDim Preserve ClassTokBitola(1 To ClassTokCount)
    ClassTokKeys(ClassTokCount) = NormalizeSignal(keyStr)
    ClassTokCor(ClassTokCount) = NormalizeSignal(cor)
    ClassTokBitola(ClassTokCount) = bitola
End Sub

' =====================================================================================
' IGNORAR PÁGINAS / IGNORAR SINAIS / DADOS DO PROJETO / UTIL
' (mantidos iguais ao seu código anterior)
' =====================================================================================

Private Function LoadIgnorePageRanges() As Collection
    Dim ws As Worksheet: Set ws = GetDataSheet()
    If ws Is Nothing Then Set LoadIgnorePageRanges = Nothing: Exit Function

    Dim hdr As Range
    Set hdr = FindCellAny(ws, Array("PÁGINAS À IGNORAR", "PAGINAS A IGNORAR", "PÁGINAS A IGNORAR"))
    If hdr Is Nothing Then Set LoadIgnorePageRanges = Nothing: Exit Function

    Dim cLabel As Long, cStart As Long, cEnd As Long
    cLabel = hdr.Column
    cStart = hdr.Column + 1
    cEnd = hdr.Column + 2

    Dim col As Collection: Set col = New Collection
    Dim r As Long: r = hdr.Row + 1

    Do While r <= ws.Rows.Count
        Dim lbl As String
        Dim vStart As Variant, vEnd As Variant
        Dim a As Long, b As Long

        lbl = Trim$(CStr(ws.Cells(r, cLabel).Value))
        vStart = ws.Cells(r, cStart).Value
        vEnd = ws.Cells(r, cEnd).Value

        If Len(lbl) = 0 And Len(Trim$(CStr(vStart))) = 0 And Len(Trim$(CStr(vEnd))) = 0 Then Exit Do

        a = ParseLongSafe(vStart)
        b = ParseLongSafe(vEnd)

        If a <> 0 Or b <> 0 Then
            If a = 0 Then a = b
            If b = 0 Then b = a
            If a > b Then
                Dim t As Long: t = a: a = b: b = t
            End If
            col.Add Array(a, b)
        End If

        r = r + 1
        If r > hdr.Row + 200 Then Exit Do
    Loop

    Set LoadIgnorePageRanges = col
End Function

Private Function ShouldIgnorePage(ByVal pageNum As Long, ByVal ranges As Collection) As Boolean
    ShouldIgnorePage = False
    If pageNum <= 0 Then Exit Function
    If ranges Is Nothing Then Exit Function
    If ranges.Count = 0 Then Exit Function

    Dim i As Long, ab As Variant
    For i = 1 To ranges.Count
        ab = ranges(i)
        If pageNum >= CLng(ab(0)) And pageNum <= CLng(ab(1)) Then
            ShouldIgnorePage = True
            Exit Function
        End If
    Next i
End Function

Private Function ParseLongSafe(ByVal v As Variant) As Long
    On Error GoTo Fail
    If IsNumeric(v) Then
        ParseLongSafe = CLng(v)
    Else
        ParseLongSafe = 0
    End If
    Exit Function
Fail:
    ParseLongSafe = 0
End Function

Private Function ExtractFirstNumberFast(ByVal s As String) As Long
    Dim i As Long, ch As Integer, n As Long, started As Boolean
    n = 0: started = False
    For i = 1 To Len(s)
        ch = Asc(Mid$(s, i, 1))
        If ch >= 48 And ch <= 57 Then
            started = True
            n = n * 10 + (ch - 48)
        ElseIf started Then
            Exit For
        End If
    Next i
    ExtractFirstNumberFast = n
End Function

Private Function LoadIgnoreSignals() As Object
    Dim ws As Worksheet: Set ws = GetDataSheet()
    If ws Is Nothing Then Set LoadIgnoreSignals = Nothing: Exit Function

    Dim titleCell As Range
    Set titleCell = FindCellAny(ws, Array("SINAIS À IGNORAR", "SINAIS A IGNORAR"))
    If titleCell Is Nothing Then Set LoadIgnoreSignals = Nothing: Exit Function

    Dim hdrRow As Long, cSignal As Long, off As Long
    cSignal = 0
    For off = 1 To 4
        hdrRow = titleCell.Row + off
        cSignal = FindHeaderInRowWithin(ws, hdrRow, titleCell.Column, titleCell.Column + 6, "SINAL")
        If cSignal <> 0 Then Exit For
    Next off
    If cSignal = 0 Then Set LoadIgnoreSignals = Nothing: Exit Function

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim r As Long: r = hdrRow + 1
    Do While r <= ws.Rows.Count
        Dim vSig As String
        vSig = Trim$(CStr(ws.Cells(r, cSignal).Value))
        If Len(vSig) = 0 Then Exit Do
        dict(NormalizeSignal(vSig)) = 1
        r = r + 1
        If r > hdrRow + 5000 Then Exit Do
    Loop

    Set LoadIgnoreSignals = dict
End Function

Private Function FindHeaderInRowWithin(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal colStart As Long, ByVal colEnd As Long, ByVal headerText As String) As Long
    Dim c As Long, v As String
    If colStart < 1 Then colStart = 1
    If colEnd > ws.Columns.Count Then colEnd = ws.Columns.Count

    For c = colStart To colEnd
        v = CStr(ws.Cells(rowNum, c).Value)
        If Len(v) <> 0 Then
            If InStr(1, UCase$(v), UCase$(headerText), vbTextCompare) > 0 Then
                FindHeaderInRowWithin = c
                Exit Function
            End If
        End If
    Next c

    FindHeaderInRowWithin = 0
End Function

Private Sub LoadProjectHeaderData()
    Dim ws As Worksheet
    Set ws = GetDataSheet()

    ProjLabels(1) = "CONTRATO:"
    ProjLabels(2) = "EMPREEND.:"
    ProjLabels(3) = "TAG:"
    ProjLabels(4) = "TIPO:"
    ProjLabels(5) = "CLIENTE:"
    ProjLabels(6) = "N°(D):"

    Dim i As Long
    For i = 1 To 6: ProjValues(i) = "": Next i
    If ws Is Nothing Then Exit Sub

    For i = 1 To 6
        ProjValues(i) = CStr(ws.Cells(i, "C").Value)
    Next i
End Sub

Private Function GetDataSheet() As Worksheet
    On Error Resume Next
    Set GetDataSheet = ThisWorkbook.Worksheets(DATA_SHEET_1)
    On Error GoTo 0
    If GetDataSheet Is Nothing Then
        On Error Resume Next
        Set GetDataSheet = ThisWorkbook.Worksheets(DATA_SHEET_2)
        On Error GoTo 0
    End If
End Function

Private Function LoadCableClassification() As Object
    Dim ws As Worksheet: Set ws = GetDataSheet()
    If ws Is Nothing Then Set LoadCableClassification = Nothing: Exit Function

    Dim headerCell As Range
    Set headerCell = FindCell(ws, "SINAL (Op. 1)")
    If headerCell Is Nothing Then Set LoadCableClassification = Nothing: Exit Function

    Dim r0 As Long: r0 = headerCell.Row
    Dim cOp1 As Long: cOp1 = headerCell.Column
    Dim cOp2 As Long: cOp2 = cOp1 + 1
    Dim cOp3 As Long: cOp3 = cOp1 + 2

    Dim cCor As Long, cBitola As Long
    cCor = FindHeaderInRow(ws, r0, "COR")
    cBitola = FindHeaderInRow(ws, r0, "SESSÃO/BITOLA")
    If cBitola = 0 Then cBitola = FindHeaderInRow(ws, r0, "SEÇÃO/BITOLA")

    If cCor = 0 Or cBitola = 0 Then Set LoadCableClassification = Nothing: Exit Function

    Dim dict As Object: Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = vbTextCompare

    Dim r As Long: r = r0 + 1
    Do While True
        Dim v1 As String, v2 As String, v3 As String
        Dim cor As String, bitola As String

        v1 = Trim$(CStr(ws.Cells(r, cOp1).Value))
        v2 = Trim$(CStr(ws.Cells(r, cOp2).Value))
        v3 = Trim$(CStr(ws.Cells(r, cOp3).Value))
        cor = Trim$(CStr(ws.Cells(r, cCor).Value))
        bitola = Trim$(CStr(ws.Cells(r, cBitola).Value))

        If Len(v1) = 0 And Len(v2) = 0 And Len(v3) = 0 And Len(cor) = 0 And Len(bitola) = 0 Then Exit Do

        If Len(cor) > 0 Then
            cor = NormalizeSignal(cor)
            RegisterColorStyle cor, ws.Cells(r, cCor)
        End If

        If Len(v1) > 0 Then dict(NormalizeSignal(v1)) = Array(cor, bitola)
        If Len(v2) > 0 Then dict(NormalizeSignal(v2)) = Array(cor, bitola)
        If Len(v3) > 0 Then dict(NormalizeSignal(v3)) = Array(cor, bitola)

        r = r + 1
        If r > 5000 Then Exit Do
    Loop

    Set LoadCableClassification = dict
End Function

Private Function FindCell(ByVal ws As Worksheet, ByVal what As String) As Range
    On Error Resume Next
    Set FindCell = ws.Cells.Find(what:=what, LookIn:=xlValues, LookAt:=xlPart, MatchCase:=False)
    On Error GoTo 0
End Function

Private Function FindCellAny(ByVal ws As Worksheet, ByVal arr As Variant) As Range
    Dim i As Long, f As Range
    For i = LBound(arr) To UBound(arr)
        Set f = FindCell(ws, CStr(arr(i)))
        If Not f Is Nothing Then
            Set FindCellAny = f
            Exit Function
        End If
    Next i
    Set FindCellAny = Nothing
End Function

Private Function FindHeaderInRow(ByVal ws As Worksheet, ByVal rowNum As Long, ByVal headerText As String) As Long
    Dim rng As Range, c As Range
    Set rng = ws.Rows(rowNum)
    For Each c In rng.Cells
        If Len(c.Value) <> 0 Then
            If InStr(1, UCase$(CStr(c.Value)), UCase$(headerText), vbTextCompare) > 0 Then
                FindHeaderInRow = c.Column
                Exit Function
            End If
        End If
        If c.Column > 120 Then Exit For
    Next c
    FindHeaderInRow = 0
End Function

Private Function NormalizeSignal(ByVal s As String) As String
    s = CStr(s)
    s = Replace(s, vbCr, "")
    s = Replace(s, vbLf, "")
    s = Replace(s, ChrW(160), " ")
    s = Trim$(s)
    Do While InStr(1, s, "  ", vbBinaryCompare) > 0
        s = Replace(s, "  ", " ")
    Loop
    NormalizeSignal = UCase$(s)
End Function

' =====================================================================================
' Leitura do pin em 1 SetId
' =====================================================================================
Private Sub ReadPinBasics(ByVal pinId As Long, ByRef pinLabel As String, ByRef sigName As String, ByRef sheetId As Long, ByRef x As Double, ByRef y As Double, ByRef grid As Variant)
    Dim pinName As String, portName As String
    sigName = vbNullString
    sheetId = 0
    x = 0: y = 0: grid = vbNullString

    On Error Resume Next
    Pin.SetId pinId
    pinName = Pin.GetName
    portName = Pin.GetPortName
    sigName = Pin.GetSignalName
    sheetId = Pin.GetSchemaLocation(x, y, grid)
    On Error GoTo 0

    If Len(portName) > 0 Then
        pinLabel = pinName & "." & portName
    Else
        pinLabel = pinName
    End If
End Sub

Private Sub GetDeviceInfoFromPin(ByVal pinId As Long, ByRef devName As String, ByRef devLoc As String)
    devName = ""
    devLoc = ""
    On Error Resume Next
    Device.SetId pinId
    devName = CStr(Device.GetName)
    devLoc = CStr(Device.GetLocation)
    On Error GoTo 0
End Sub

' =====================================================================================
' Sort
' =====================================================================================
Private Sub QuickSortByKey(ByRef data() As Variant, ByRef keys() As String, ByVal first As Long, ByVal last As Long, ByVal colCount As Long)
    Dim i As Long, j As Long
    Dim pivot As String
    Dim tmpKey As String
    Dim c As Long
    Dim tmpVal As Variant

    i = first
    j = last
    pivot = keys((first + last) \ 2)

    Do While i <= j
        Do While keys(i) < pivot: i = i + 1: Loop
        Do While keys(j) > pivot: j = j - 1: Loop

        If i <= j Then
            tmpKey = keys(i)
            keys(i) = keys(j)
            keys(j) = tmpKey

            For c = 1 To colCount
                tmpVal = data(i, c)
                data(i, c) = data(j, c)
                data(j, c) = tmpVal
            Next c

            i = i + 1
            j = j - 1
        End If
    Loop

    If first < j Then QuickSortByKey data, keys, first, j, colCount
    If i < last Then QuickSortByKey data, keys, i, last, colCount
End Sub

' =====================================================================================
' Buckets / sheets
' =====================================================================================
Private Sub BucketAdd(ByVal buckets As Object, ByVal moduleName As String, ByVal rowArr As Variant, ByVal keyStr As String)
    Dim b As Object
    If Not buckets.Exists(moduleName) Then
        Set b = CreateObject("Scripting.Dictionary")
        b.Add "Rows", New Collection
        b.Add "Keys", New Collection
        buckets.Add moduleName, b
    Else
        Set b = buckets(moduleName)
    End If

    b("Rows").Add rowArr
    b("Keys").Add keyStr
End Sub

Private Function MakeRow(ByVal n As Variant, ByVal folha As Variant, ByVal grid As Variant, ByVal depara As Variant, ByVal cor As Variant, ByVal bitola As Variant, ByVal sig As Variant) As Variant
    Dim a(1 To 8) As Variant
    a(1) = n
    a(2) = folha
    a(3) = grid
    a(4) = depara
    a(5) = cor
    a(6) = bitola
    a(7) = sig
    a(8) = vbNullString
    MakeRow = a
End Function

Private Function BuildOrderedModuleList(ByVal buckets As Object) As Collection
    Dim modules As Collection: Set modules = New Collection
    Dim k As Variant

    For Each k In buckets.keys
        If CStr(k) <> SHEET_BETWEEN And CStr(k) <> SHEET_NOLOC And CStr(k) <> SHEET_NAOCAD Then
            modules.Add CStr(k)
        End If
    Next k

    Dim arr() As String, i As Long, j As Long
    If modules.Count > 0 Then
        ReDim arr(1 To modules.Count)
        For i = 1 To modules.Count
            arr(i) = modules(i)
        Next i

        For i = LBound(arr) To UBound(arr) - 1
            For j = i + 1 To UBound(arr)
                If ModuleSortKey(arr(j)) < ModuleSortKey(arr(i)) Then
                    Dim tmp As String
                    tmp = arr(i): arr(i) = arr(j): arr(j) = tmp
                End If
            Next j
        Next i
    End If

    Dim out As New Collection
    If modules.Count > 0 Then
        For i = LBound(arr) To UBound(arr)
            out.Add arr(i)
        Next i
    End If

    If buckets.Exists(SHEET_NAOCAD) Then out.Add SHEET_NAOCAD
    If buckets.Exists(SHEET_BETWEEN) Then out.Add SHEET_BETWEEN
    If buckets.Exists(SHEET_NOLOC) Then out.Add SHEET_NOLOC

    Set BuildOrderedModuleList = out
End Function

Private Function ModuleSortKey(ByVal s As String) As Long
    Dim n As Long: n = ExtractFirstNumberFast(s)
    If n <= 0 Then n = 999999
    ModuleSortKey = n
End Function

Private Sub ReorderWorkbookSheets(ByVal moduleList As Collection)
    Dim dataWs As Worksheet
    Set dataWs = GetDataSheet()
    If dataWs Is Nothing Then Exit Sub

    dataWs.Move Before:=ThisWorkbook.Worksheets(1)

    Dim i As Long
    Dim lastPos As Worksheet
    Set lastPos = dataWs

    For i = 1 To moduleList.Count
        Dim ws As Worksheet
        Set ws = ThisWorkbook.Worksheets(CStr(moduleList(i)))
        ws.Move After:=lastPos
        Set lastPos = ws
    Next i
End Sub

Private Sub CleanupGeneratedSheets()
    Application.DisplayAlerts = False

    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = SHEET_BETWEEN Or ws.Name = SHEET_NOLOC Or ws.Name = SHEET_NAOCAD Then
            ws.Delete
        ElseIf UCase$(Left$(ws.Name, 6)) = "MÓDUL" Or UCase$(Left$(ws.Name, 6)) = "MODUL" Then
            If Not IsDataSheet(ws) Then ws.Delete
        End If
    Next ws

    Application.DisplayAlerts = True
End Sub

Private Function IsDataSheet(ByVal ws As Worksheet) As Boolean
    Dim d As Worksheet
    Set d = GetDataSheet()
    If d Is Nothing Then
        IsDataSheet = False
    Else
        IsDataSheet = (ws.Name = d.Name)
    End If
End Function

Private Function ResolveModuleSheet(ByVal locA As String, ByVal locB As String) As String
    locA = Trim$(locA)
    locB = Trim$(locB)

    ' 1) Só vai pra "Sem Localização" se OS DOIS estiverem vazios
    If Len(locA) = 0 And Len(locB) = 0 Then
        ResolveModuleSheet = SHEET_NOLOC
        Exit Function
    End If

    ' 2) Se apenas um tiver localização, usa a localização existente
    If Len(locA) = 0 Then
        ResolveModuleSheet = SanitizeSheetName(locB)
        Exit Function
    End If

    If Len(locB) = 0 Then
        ResolveModuleSheet = SanitizeSheetName(locA)
        Exit Function
    End If

    ' 3) Se os dois têm localização
    If StrComp(locA, locB, vbTextCompare) = 0 Then
        ResolveModuleSheet = SanitizeSheetName(locA)
    Else
        ResolveModuleSheet = SHEET_BETWEEN
    End If
End Function

Private Function ConnLocationText(ByVal locA As String, ByVal locB As String) As String
    locA = Trim$(CStr(locA))
    locB = Trim$(CStr(locB))

    If Len(locA) = 0 And Len(locB) = 0 Then
        ConnLocationText = "SEM LOCALIZAÇÃO"
    ElseIf Len(locA) = 0 Then
        ConnLocationText = locB
    ElseIf Len(locB) = 0 Then
        ConnLocationText = locA
    ElseIf StrComp(locA, locB, vbTextCompare) = 0 Then
        ConnLocationText = locA
    Else
        ConnLocationText = locA & " <> " & locB
    End If
End Function

Private Function SanitizeSheetName(ByVal s As String) As String
    s = Trim$(s)
    If Len(s) = 0 Then
        SanitizeSheetName = SHEET_NOLOC
        Exit Function
    End If

    Dim badChars As Variant, ch As Variant
    badChars = Array("/", "\", "?", "*", "[", "]", ":", "'")
    For Each ch In badChars
        s = Replace(s, CStr(ch), " ")
    Next ch
    s = Application.WorksheetFunction.Trim(s)

    If Len(s) > 31 Then s = Left$(s, 31)
    If Len(s) = 0 Then s = SHEET_NOLOC

    SanitizeSheetName = s
End Function

Private Function PadRight(ByVal s As String, ByVal totalLen As Long) As String
    s = Trim$(s)
    If Len(s) >= totalLen Then
        PadRight = Left$(s, totalLen)
    Else
        PadRight = s & Space$(totalLen - Len(s))
    End If
End Function

Private Function PadNum(ByVal n As Long, ByVal digits As Long) As String
    PadNum = Right$(String$(digits, "0") & CStr(n), digits)
End Function

Private Function GetOrCreateSheet(ByVal Name As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateSheet = ThisWorkbook.Worksheets(Name)
    On Error GoTo 0

    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        GetOrCreateSheet.Name = Name
    End If
End Function

' =====================================================================================
' E3 compat
' =====================================================================================
Private Function GetProjectObject(ByVal AppObj As Object, ByVal JobObj As Object) As Object
    Dim o As Object

    On Error Resume Next
    Set o = AppObj.CreateProjectObject
    On Error GoTo 0
    If Not o Is Nothing Then
        Set GetProjectObject = o
        Exit Function
    End If

    On Error Resume Next
    Set o = JobObj.CreateProjectObject
    On Error GoTo 0
    If Not o Is Nothing Then
        Set GetProjectObject = o
        Exit Function
    End If

    Set GetProjectObject = JobObj
End Function

Private Function GetConnectionIdsCompat(ByVal prjObj As Object, ByVal JobObj As Object, ByRef ids As Variant) As Long
    Dim c As Long
    On Error Resume Next
    c = prjObj.GetConnectionIds(ids)
    On Error GoTo 0
    If c > 0 Then
        GetConnectionIdsCompat = c
        Exit Function
    End If

    On Error Resume Next
    c = JobObj.GetConnectionIds(ids)
    On Error GoTo 0
    GetConnectionIdsCompat = c
End Function

Private Function BuildSheetOrderMap(ByVal prjObj As Object, ByVal JobObj As Object) As Object
    Dim dict As Object
    Dim shtIds As Variant
    Dim i As Long, cnt As Long

    Set dict = CreateObject("Scripting.Dictionary")

    On Error Resume Next
    cnt = prjObj.GetSheetIds(shtIds)
    On Error GoTo 0

    If cnt <= 0 Then
        On Error Resume Next
        cnt = JobObj.GetSheetIds(shtIds)
        On Error GoTo 0
    End If

    If cnt > 0 Then
        For i = 1 To cnt
            dict(CStr(shtIds(i))) = i
        Next i
    End If

    Set BuildSheetOrderMap = dict
End Function

Private Function SafeGetLong(ByVal obj As Object, ByVal methodName As String) As Long
    On Error Resume Next
    SafeGetLong = CLng(CallByName(obj, methodName, VbMethod))
    On Error GoTo 0
End Function

Private Function ConnectToE3() As Object
    Dim disp As Object, viewer As Object
    Dim lst As Variant, e3Obj As Object
    Dim processCnt As Long

    On Error Resume Next
    Set disp = CreateObject("CT.Dispatcher")
    Set viewer = CreateObject("CT.DispatcherViewer")
    On Error GoTo 0

    Set ConnectToE3 = Nothing

    If Not disp Is Nothing Then
        processCnt = disp.GetE3Applications(lst)

        If processCnt > 1 Then
            If viewer.ShowViewer(e3Obj) = True Then
                Set ConnectToE3 = e3Obj
            Else
                Exit Function
            End If
        ElseIf processCnt > 0 Then
            Set ConnectToE3 = CreateObject("CT.Application")
        Else
            Exit Function
        End If
    Else
        On Error Resume Next
        Set ConnectToE3 = CreateObject("CT.Application")
        On Error GoTo 0
    End If
End Function


