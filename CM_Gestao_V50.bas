Attribute VB_Name = "CM_Gestao_V50"
Option Explicit
' Casa Marques | V5.0. Instalador aditivo. Não modifica módulos, fórmulas ou fontes anteriores.
Private Const SH_PARAM As String = "PARAM V5"
Private Const SH_ACAO As String = "PLANO DE ACAO"
Private Const TB_PARAM As String = "tParametrosV5"
Private Const TB_ACAO As String = "tAcoesV5"

Private Function CM50_Sheet(ByVal nome As String) As Worksheet
    On Error Resume Next
    Set CM50_Sheet = ThisWorkbook.Worksheets(nome)
    On Error GoTo 0
End Function
Private Function CM50_Table(ByVal nome As String) As ListObject
    Dim ws As Worksheet, t As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each t In ws.ListObjects
            If StrComp(t.Name, nome, vbTextCompare) = 0 Then
                Set CM50_Table = t
                Exit Function
            End If
        Next t
    Next ws
End Function
Private Function CM50_Backup() As String
    Dim p As String, base As String, i As Long
    If Len(ThisWorkbook.Path) = 0 Or ThisWorkbook.ReadOnly Then Err.Raise 5, , "Salve a planilha XLSM em um local gravável."
    base = ThisWorkbook.Path & Application.PathSeparator & "Backup_antes_V50_" & Format$(Now, "yyyymmdd_hhnnss")
    p = base & ".xlsm"
    Do While Len(Dir$(p)) > 0
        i = i + 1
        p = base & "_" & i & ".xlsm"
    Loop
    ThisWorkbook.SaveCopyAs p
    CM50_Backup = p
End Function
Private Function CM50_Referencia() As Date
    Dim v As Variant
    v = ThisWorkbook.Worksheets("CENTRAL").Range("B4").Value
    If IsError(v) Then Err.Raise 5, , "Data inválida na CENTRAL."
    If Not IsDate(v) Then
        If Not IsNumeric(v) Then Err.Raise 5, , "Informe a data de referência na CENTRAL."
    End If
    If CDbl(CDate(v)) <= 0 Then Err.Raise 5, , "Informe a data de referência na CENTRAL."
    CM50_Referencia = DateValue(CDate(v))
End Function
Private Sub CM50_Botao(ByVal s As Worksheet, ByVal nome As String, ByVal titulo As String, ByVal destino As String, ByVal area As String, ByVal cor As Long)
    Dim z As Shape, r As Range
    Set r = s.Range(area)
    Set z = s.Shapes.AddShape(msoShapeRoundedRectangle, r.Left, r.Top, r.Width, r.Height)
    With z
        .Name = nome
        .Fill.ForeColor.RGB = cor
        .Line.Visible = msoFalse
        .TextFrame.Characters.Text = titulo
        .TextFrame.Characters.Font.Name = "Segoe UI"
        .TextFrame.Characters.Font.Size = 10
        .TextFrame.Characters.Font.Color = vbWhite
        .TextFrame.Characters.Font.Bold = True
        .TextFrame.HorizontalAlignment = xlHAlignCenter
        .TextFrame.VerticalAlignment = xlVAlignCenter
        .OnAction = "'" & Replace(ThisWorkbook.Name, "'", "''") & "'!" & destino
        .Placement = xlMove
    End With
End Sub
Private Sub CM50_Cabecalho(ByVal s As Worksheet, ByVal titulo As String, ByVal ult As Long)
    With s
        .Tab.Color = RGB(23, 63, 125)
        .Columns("A:A").ColumnWidth = 2
        .Range(.Cells(2, 2), .Cells(16, ult)).Font.Name = "Segoe UI"
        .Range(.Cells(2, 2), .Cells(16, ult)).Font.Size = 10
        .Cells(2, 2).Value2 = titulo
        .Cells(2, 2).Font.Size = 14
        .Cells(2, 2).Font.Bold = True
        .Cells(2, 2).Font.Color = RGB(16, 42, 82)
        With .Range(.Cells(2, 2), .Cells(2, ult)).Borders(xlEdgeBottom)
            .Color = RGB(192, 206, 226)
            .LineStyle = xlContinuous
            .Weight = xlThin
        End With
        .Cells(3, 2).Value2 = .Name
        .Cells(3, 2).Font.Color = RGB(81, 100, 123)
        .Rows(2).RowHeight = 24
        .Rows(3).RowHeight = 17
        .Rows(4).RowHeight = 9
    End With
End Sub
Private Sub CM50_Colunas(ByVal s As Worksheet, ByVal lin As Long, ByVal headers As Variant)
    Dim i As Long
    For i = LBound(headers) To UBound(headers)
        s.Cells(lin, 2 + i).Value2 = headers(i)
    Next i
End Sub
Private Sub CM50_ValidacaoLista(ByVal r As Range, ByVal lista As String)
    With r.Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:=lista
        .IgnoreBlank = True
        .InCellDropdown = True
        .ShowError = True
        .ErrorTitle = "Valor inválido"
        .ErrorMessage = "Escolha uma opção da lista."
    End With
End Sub
Private Sub CM50_ProtegerParametros(ByVal t As ListObject)
    Dim s As Worksheet
    Set s = t.Parent
    s.Unprotect
    s.Cells.Locked = True
    If Not t.DataBodyRange Is Nothing Then
        With t.DataBodyRange
            .Locked = False
            .Interior.Color = RGB(255, 246, 219)
            .NumberFormat = "0%"
            With .Validation
                .Delete
                .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, Operator:=xlBetween, Formula1:=0, Formula2:=1
                .IgnoreBlank = False
                .ShowError = True
                .ErrorMessage = "Informe um percentual entre 0% e 100%."
            End With
        End With
    End If
    s.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True, UserInterfaceOnly:=True
End Sub
Private Sub CM50_ProtegerAcoes(ByVal t As ListObject)
    Dim s As Worksheet, sep As String, r As Range, rr As Range
    Set s = t.Parent
    sep = Application.International(xlListSeparator)
    s.Unprotect
    s.Cells.Locked = True
    If Not t.DataBodyRange Is Nothing Then
        Set r = t.DataBodyRange
        r.Locked = False
        r.Font.Name = "Segoe UI"
        r.Font.Size = 10
        r.VerticalAlignment = xlCenter
        r.WrapText = True
        r.Rows.AutoFit
        For Each rr In r.Rows
            If rr.RowHeight < 32 Then rr.RowHeight = 32
        Next rr
        t.ListColumns("ID").DataBodyRange.Locked = True
        t.ListColumns("ChaveOrigem").DataBodyRange.Locked = True
        t.ListColumns("ID").DataBodyRange.Interior.Color = RGB(232, 238, 247)
        t.ListColumns("Competencia").DataBodyRange.NumberFormat = "mm/yyyy"
        t.ListColumns("RCA").DataBodyRange.NumberFormat = "0"
        t.ListColumns("Abertura").DataBodyRange.NumberFormat = "dd/mm/yyyy"
        t.ListColumns("Prazo").DataBodyRange.NumberFormat = "dd/mm/yyyy"
        t.ListColumns("Conclusao").DataBodyRange.NumberFormat = "dd/mm/yyyy"
        t.ListColumns("Referencia").DataBodyRange.NumberFormat = "dd/mm/yyyy"
        CM50_ValidacaoLista t.ListColumns("Status").DataBodyRange, "PENDENTE" & sep & "EM ANDAMENTO" & sep & "CONCLUÍDA" & sep & "CANCELADA"
    End If
    s.Protect DrawingObjects:=True, Contents:=True, Scenarios:=True, AllowFiltering:=True, UserInterfaceOnly:=True
End Sub
Private Sub CM50_CriarParametros(ByVal s As Worksheet)
    Dim t As ListObject, a As Variant, i As Long
    CM50_Cabecalho s, "Parâmetros do scorecard comercial", 8
    s.Range("B5").Value2 = "Pesos somam 100%. Limites de qualidade são editáveis, exclusivos do scorecard."
    CM50_Colunas s, 7, Array("PesoFat", "PesoCob", "PesoMix", "PesoDev", "PesoAtend", "LimiteDev", "MinAtend")
    a = Array(0.5, 0.2, 0.2, 0.05, 0.05, 0.03, 0.9)
    For i = 0 To UBound(a)
        s.Cells(8, 2 + i).Value2 = a(i)
    Next i
    Set t = s.ListObjects.Add(xlSrcRange, s.Range("B7:H8"), , xlYes)
    t.Name = TB_PARAM
    t.TableStyle = "TableStyleMedium2"
    s.Range("B7:H7").Interior.Color = RGB(16, 42, 82)
    s.Range("B7:H7").Font.Color = vbWhite
    s.Range("B:H").ColumnWidth = 16
    s.Range("B10").Value2 = "Total pesos:"
    s.Range("C10").Formula = "=SUM(B8:F8)"
    s.Range("C10").NumberFormat = "0%"
    s.Range("D10").Formula = "=IF(AND(COUNT(B8:H8)=7,MIN(B8:H8)>0,MAX(B8:H8)<=1,ABS(C10-1)<0.000001),""OK"",""REVISAR"")"
    s.Range("D10").Font.Bold = True
    s.Range("B12").Value2 = "Fat, cobertura e mix: ritmo proporcional ao calendário, limitado a 100 pontos."
    s.Range("B13").Value2 = "Devoluções: 100 pontos até o limite; acima, limite / taxa. Atendimento: taxa / mínimo, até 100."
    s.Range("B14").Value2 = "Sem base em qualquer critério: sem score. Ajuste apenas os valores da linha 8."
    s.Rows("7:8").RowHeight = 23
    s.Range("B7:H7").HorizontalAlignment = xlCenter
    CM50_Botao s, "CM50P_ED", "LIBERAR CAMPOS", "CM50_LiberarCampos", "B16:C17", RGB(23, 63, 125)
    CM50_Botao s, "CM50P_SAVE", "VALIDAR E SALVAR", "CM50_SalvarGestao", "D16:E17", RGB(34, 116, 78)
    CM50_Botao s, "CM50P_AC", "PLANO DE AÇÃO", "CM50_AbrirAcoes", "F16:G17", RGB(81, 100, 123)
    CM50_ProtegerParametros t
End Sub
Private Sub CM50_CriarAcoes(ByVal s As Worksheet)
    Dim t As ListObject, i As Long, a As Variant
    CM50_Cabecalho s, "Plano de ação comercial", 17
    s.Range("B5").Value2 = "Cadastre intervenções, responsável, prazo e resultado. RCA 0 = ação geral. Use NOVA AÇÃO para criar ID."
    s.Range("B6").Value2 = "As prioridades V4 podem ser importadas como rascunhos. Após atualizar rotinas, use LIBERAR CAMPOS."
    CM50_Colunas s, 10, Array("ID", "Competencia", "RCA", "Nome", "Abertura", "Origem", "Prioridade", "Tema", "Acao", "Responsavel", "Prazo", "Status", "Conclusao", "Resultado", "Referencia", "ChaveOrigem")
    Set t = s.ListObjects.Add(xlSrcRange, s.Range("B10:Q11"), , xlYes)
    t.Name = TB_ACAO
    t.TableStyle = "TableStyleMedium2"
    t.HeaderRowRange.Interior.Color = RGB(16, 42, 82)
    t.HeaderRowRange.Font.Color = vbWhite
    t.HeaderRowRange.WrapText = True
    t.HeaderRowRange.HorizontalAlignment = xlCenter
    a = Array(8, 15, 9, 28, 14, 13, 11, 24, 46, 23, 14, 20, 14, 40, 14)
    For i = 0 To UBound(a)
        s.Columns(2 + i).ColumnWidth = a(i)
    Next i
    s.Columns("Q:Q").Hidden = True
    s.Rows(10).RowHeight = 24
    CM50_Botao s, "CM50A_NEW", "NOVA AÇÃO", "CM50_NovaAcao", "B8:C9", RGB(23, 63, 125)
    CM50_Botao s, "CM50A_GEN", "GERAR PRIORIDADES V4", "CM50_GerarPrioridades", "D8:F9", RGB(23, 63, 125)
    CM50_Botao s, "CM50A_EDIT", "LIBERAR CAMPOS", "CM50_LiberarCampos", "G8:H9", RGB(81, 100, 123)
    CM50_Botao s, "CM50A_SAVE", "VALIDAR E SALVAR", "CM50_SalvarGestao", "I8:J9", RGB(34, 116, 78)
    CM50_Botao s, "CM50A_PARAM", "PARÂMETROS SCORE", "CM50_AbrirParametros", "K8:L9", RGB(81, 100, 123)
    CM50_Botao s, "CM50A_V4", "INTELIGÊNCIA V4", "CM50_AbrirV4", "M8:N9", RGB(81, 100, 123)
    With s.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$10"
    End With
    CM50_ProtegerAcoes t
End Sub
Public Sub CM50_InstalarGestao()
    Dim s1 As Worksheet, s2 As Worksheet, t1 As ListObject, t2 As ListObject
    Dim b As String, errText As String, upd As Boolean
    upd = Application.ScreenUpdating
    On Error GoTo Falha
    If CM50_Table("tInteligenciaRCA") Is Nothing Then Err.Raise 5, , "Instale e homologue a V4.0 antes da V5."
    Set s1 = CM50_Sheet(SH_PARAM)
    Set s2 = CM50_Sheet(SH_ACAO)
    Set t1 = CM50_Table(TB_PARAM)
    Set t2 = CM50_Table(TB_ACAO)
    If Not s1 Is Nothing Or Not s2 Is Nothing Or Not t1 Is Nothing Or Not t2 Is Nothing Then
        If Not t1 Is Nothing And Not t2 Is Nothing Then
            MsgBox "V5 já instalada. Nenhum registro ou parâmetro foi substituído.", vbInformation
            Exit Sub
        Else
            Err.Raise 5, , "Já existe uma aba/tabela V5 parcial. Confira o backup, sem sobrescrever seus dados."
        End If
    End If
    If MsgBox("Instalar a V5 nesta planilha e criar backup? As abas anteriores serão preservadas.", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    b = CM50_Backup()
    Application.ScreenUpdating = False
    Set s1 = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    s1.Name = SH_PARAM
    CM50_CriarParametros s1
    Set s2 = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    s2.Name = SH_ACAO
    CM50_CriarAcoes s2
    s1.Activate
    ActiveWindow.DisplayGridlines = False
    s2.Activate
    ActiveWindow.DisplayGridlines = False
    ActiveWindow.FreezePanes = False
    s2.Range("E11").Select
    ActiveWindow.FreezePanes = True
    ThisWorkbook.Save
    Application.ScreenUpdating = upd
    MsgBox "V5 instalada. Preencha o plano de ação ou gere as prioridades. Backup: " & b, vbInformation
    Exit Sub
Falha:
    errText = Err.Description
    Application.ScreenUpdating = upd
    MsgBox "Instalação interrompida: " & errText & vbCrLf & "Backup: " & b & vbCrLf & "Se houve alteração parcial, feche sem salvar e use o backup.", vbExclamation
End Sub
Public Sub CM50_AbrirAcoes()
    ThisWorkbook.Worksheets(SH_ACAO).Activate
End Sub
Public Sub CM50_AbrirParametros()
    ThisWorkbook.Worksheets(SH_PARAM).Activate
End Sub
Public Sub CM50_AbrirV4()
    ThisWorkbook.Worksheets("INTELIGENCIA").Activate
End Sub
Public Sub CM50_LiberarCampos()
    On Error GoTo Falha
    CM50_ProtegerParametros CM50_Table(TB_PARAM)
    CM50_ProtegerAcoes CM50_Table(TB_ACAO)
    MsgBox "Campos de alimentação liberados; cabeçalhos e IDs protegidos.", vbInformation
    Exit Sub
Falha:
    MsgBox "Não foi possível liberar os campos: " & Err.Description, vbExclamation
End Sub
Private Function CM50_ProximoID(ByVal t As ListObject) As Long
    Dim c As Range, maxID As Long
    If Not t.DataBodyRange Is Nothing Then
        For Each c In t.ListColumns("ID").DataBodyRange
            If Not IsError(c.Value2) Then
                If IsNumeric(c.Value2) Then
                    If CDbl(c.Value2) > maxID And CDbl(c.Value2) < 2147483646# Then maxID = CLng(c.Value2)
                End If
            End If
        Next c
    End If
    CM50_ProximoID = maxID + 1
End Function
Private Function CM50_LinhaNova(ByVal t As ListObject) As Range
    Dim z As ListRow
    If Not t.DataBodyRange Is Nothing Then
        For Each z In t.ListRows
            If Application.CountA(z.Range) = 0 Then
                Set CM50_LinhaNova = z.Range
                Exit Function
            End If
        Next z
    End If
    Set z = t.ListRows.Add
    Set CM50_LinhaNova = z.Range
End Function
Private Sub CM50_Set(ByVal t As ListObject, ByVal r As Range, ByVal nome As String, ByVal v As Variant)
    r.Cells(1, t.ListColumns(nome).Index).Value2 = v
End Sub
Private Function CM50_Get(ByVal t As ListObject, ByVal r As Range, ByVal nome As String) As Variant
    CM50_Get = r.Cells(1, t.ListColumns(nome).Index).Value2
End Function
Private Sub CM50_Preencher(ByVal t As ListObject, ByVal r As Range, ByVal ref As Date, ByVal origem As String, ByVal id As Long)
    CM50_Set t, r, "ID", id
    CM50_Set t, r, "Competencia", CDbl(DateSerial(Year(ref), Month(ref), 1))
    CM50_Set t, r, "Referencia", CDbl(ref)
    CM50_Set t, r, "Abertura", CDbl(Date)
    CM50_Set t, r, "Origem", origem
    CM50_Set t, r, "Status", "PENDENTE"
End Sub
Public Sub CM50_NovaAcao()
    Dim t As ListObject, r As Range, ref As Date, id As Long
    On Error GoTo Falha
    ref = CM50_Referencia()
    Set t = CM50_Table(TB_ACAO)
    If t Is Nothing Then Err.Raise 5, , "Instale a V5 primeiro."
    t.Parent.Unprotect
    id = CM50_ProximoID(t)
    Set r = CM50_LinhaNova(t)
    CM50_Preencher t, r, ref, "Manual", id
    CM50_ProtegerAcoes t
    t.Parent.Activate
    r.Cells(1, t.ListColumns("RCA").Index).Select
    Exit Sub
Falha:
    On Error Resume Next
    If Not t Is Nothing Then CM50_ProtegerAcoes t
    MsgBox "Ação não criada. Confira a tabela e tente novamente.", vbExclamation
End Sub
Private Function CM50_Chave(ByVal ref As Date, ByVal rca As Long, ByVal acao As String) As String
    CM50_Chave = Format$(ref, "yyyymm") & "|" & CStr(rca) & "|" & UCase$(Trim$(acao))
End Function
Private Function CM50_JaExiste(ByVal t As ListObject, ByVal ref As Date, ByVal rca As Long, ByVal acao As String) As Boolean
    Dim z As ListRow, m As Variant, cod As Variant, a As Variant, chave As Variant, alvo As String
    alvo = CM50_Chave(ref, rca, acao)
    For Each z In t.ListRows
        chave = CM50_Get(t, z.Range, "ChaveOrigem")
        If Not IsError(chave) Then
            If CStr(chave) = alvo Then
                CM50_JaExiste = True
                Exit Function
            End If
        End If
        m = CM50_Get(t, z.Range, "Competencia")
        cod = CM50_Get(t, z.Range, "RCA")
        a = CM50_Get(t, z.Range, "Acao")
        If Not IsError(m) And Not IsError(cod) And Not IsError(a) Then
            If IsNumeric(m) And IsNumeric(cod) Then
                If CDbl(m) > 0 And CLng(cod) = rca Then
                    If Year(CDate(m)) = Year(ref) And Month(CDate(m)) = Month(ref) And StrComp(Trim$(CStr(a)), Trim$(acao), vbTextCompare) = 0 Then
                        CM50_JaExiste = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next z
End Function
Public Sub CM50_GerarPrioridades()
    Dim fonte As ListObject, t As ListObject, z As ListRow, r As Range, ref As Date
    Dim cod As Variant, ordem As Variant, acao As Variant, classe As Variant, nome As Variant
    Dim n As Long, repetidas As Long, id As Long, b As String, er As String
    On Error GoTo Falha
    Application.CalculateFull
    ref = CM50_Referencia()
    If ThisWorkbook.Worksheets("CENTRAL").Range("B15").Value2 <> "OK" Or ThisWorkbook.Worksheets("CENTRAL").Range("B16").Value2 <> "OK" Or ThisWorkbook.Worksheets("CENTRAL").Range("B17").Value2 <> "OK" Or ThisWorkbook.Worksheets("PARAM V4").Range("C20").Value2 <> "OK" Then Err.Raise 5, , "Atualize e valide as três rotinas e parâmetros V4."
    If Val(ThisWorkbook.Worksheets("INTELIGENCIA").Range("L24").Value2) > 0 Then Err.Raise 5, , "Ativos não representados. Atualize a inteligência V4."
    Set fonte = CM50_Table("tInteligenciaRCA")
    Set t = CM50_Table(TB_ACAO)
    If fonte Is Nothing Or t Is Nothing Then Err.Raise 5, , "Tabelas V4/V5 não encontradas."
    If MsgBox("Criar rascunhos da fila V4 para " & Format$(ref, "dd/mm/yyyy") & "? Registros já existentes na competência não serão duplicados. Responsável e prazo ficarão para preenchimento.", vbYesNo + vbQuestion) <> vbYes Then Exit Sub
    b = CM50_Backup()
    t.Parent.Unprotect
    For Each z In fonte.ListRows
        cod = CM50_Get(fonte, z.Range, "Código RCA")
        ordem = CM50_Get(fonte, z.Range, "Ordem de prioridade")
        acao = CM50_Get(fonte, z.Range, "Ação prioritária")
        classe = CM50_Get(fonte, z.Range, "Classe financeira")
        nome = CM50_Get(fonte, z.Range, "Nome RCA")
        If Not IsError(cod) And Not IsError(ordem) And Not IsError(acao) And Not IsError(classe) And Not IsError(nome) Then
            If IsNumeric(cod) And IsNumeric(ordem) And Len(Trim$(CStr(acao))) > 0 Then
                If CLng(cod) > 0 And CLng(ordem) > 0 Then
                    If CM50_JaExiste(t, ref, CLng(cod), CStr(acao)) Then
                        repetidas = repetidas + 1
                    Else
                        id = CM50_ProximoID(t)
                        Set r = CM50_LinhaNova(t)
                        CM50_Preencher t, r, ref, "Fila V4", id
                        CM50_Set t, r, "RCA", CLng(cod)
                        CM50_Set t, r, "Nome", CStr(nome)
                        CM50_Set t, r, "Prioridade", CLng(ordem)
                        CM50_Set t, r, "Tema", CStr(classe)
                        CM50_Set t, r, "Acao", CStr(acao)
                        CM50_Set t, r, "ChaveOrigem", CM50_Chave(ref, CLng(cod), CStr(acao))
                        n = n + 1
                    End If
                End If
            End If
        End If
    Next z
    CM50_ProtegerAcoes t
    t.Parent.Activate
    ThisWorkbook.Save
    MsgBox n & " rascunho(s) criado(s); " & repetidas & " já existente(s). Informe responsável, prazo e resultado ao concluir. Backup: " & b, vbInformation
    Exit Sub
Falha:
    er = Err.Description
    On Error Resume Next
    If Not t Is Nothing Then CM50_ProtegerAcoes t
    MsgBox "Processo interrompido: " & er & vbCrLf & "Backup: " & b & vbCrLf & "Confira os registros antes de repetir.", vbExclamation
End Sub
Public Sub CM50_SalvarGestao()
    Dim t As ListObject, a As ListObject, s As Worksheet, v As Variant, i As Long, total As Double
    On Error GoTo Falha
    Set t = CM50_Table(TB_PARAM)
    Set a = CM50_Table(TB_ACAO)
    If t Is Nothing Or a Is Nothing Then Err.Raise 5, , "Instale a V5 primeiro."
    If t.ListRows.Count <> 1 Then Err.Raise 5, , "PARAM V5 deve ter exatamente uma linha."
    For i = 1 To 7
        v = t.DataBodyRange.Cells(1, i).Value2
        If IsError(v) Then Err.Raise 5, , "Parâmetro inválido."
        If Not IsNumeric(v) Then Err.Raise 5, , "Preencha todos os parâmetros."
        If CDbl(v) <= 0 Or CDbl(v) > 1 Then Err.Raise 5, , "Parâmetros devem ser maiores que zero e até 100%."
        If i <= 5 Then total = total + CDbl(v)
    Next i
    If Abs(total - 1) > 0.000001 Then Err.Raise 5, , "A soma dos cinco pesos deve ser 100%."
    CM50_ProtegerParametros t
    CM50_ProtegerAcoes a
    Application.CalculateFull
    ThisWorkbook.Save
    MsgBox "Parâmetros válidos e gestão salva. Atualize o Power BI. Os registros incompletos permanecerão visíveis no painel para revisão.", vbInformation
    Exit Sub
Falha:
    MsgBox "Revise antes de salvar a gestão: " & Err.Description, vbExclamation
End Sub
