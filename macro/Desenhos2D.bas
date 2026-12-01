Attribute VB_Name = "Desenhos2D"
' =====================================================================
'  Gerador de desenhos 2D - macro para SolidWorks
'  1ª execução: estuda a pasta de desenhos de referência (uma vez só).
'  Depois: com uma PEÇA aberta, gera o desenho; com um DESENHO revisado
'  aberto, aprende com as correções.
'  Os arquivos acervo.txt e historico.txt ficam na mesma pasta da macro.
' =====================================================================
Option Explicit

Private Type Registro
    desenho As String
    modeloDes As String      ' caminho do modelo como está gravado no desenho
    modelo As String         ' caminho real encontrado
    revisado As Boolean
    d0 As Double             ' dimensões da caixa envolvente em mm (d0 < d1 < d2)
    d1 As Double
    d2 As Double
    volume As Double         ' mm³
    area As Double           ' mm²
    recursos As String       ' "Tipo:qtd;Tipo:qtd"
    esc1 As Double
    esc2 As Double
    papel As Long
    nVistas As Long
    nCotas As Long
End Type

Const DOC_PART As Long = 1
Const DOC_ASSEMBLY As Long = 2
Const DOC_DRAWING As Long = 3
Const ABRIR_SILENCIOSO As Long = 1
Const ABRIR_LEITURA As Long = 2
Const IGNORAR As String = "|OriginProfileFeature|RefPlane|RefAxis|RefPoint|CoordSys|MaterialFolder|" & _
    "ProfileFeature|3DProfileFeature|Attribute|DetailCabinet|"

Dim swApp As Object
Dim fso As Object
Dim pasta As String
Dim acervo() As Registro
Dim nAcervo As Long

' --------------------------------------------------------------------- menu
Sub main()
    Set swApp = Application.SldWorks
    Set fso = CreateObject("Scripting.FileSystemObject")
    pasta = swApp.GetCurrentMacroPathFolder
    If Right(pasta, 1) <> "\" Then pasta = pasta & "\"

    ' Primeira vez: estuda os desenhos de referência (só acontece uma vez)
    CarregarAcervo
    If nAcervo = 0 Then
        MsgBox "Primeira execução: escolha a pasta com os desenhos de referência." & vbCrLf & _
               "A macro vai estudar esses desenhos uma única vez.", vbInformation
        Indexar
        Exit Sub
    End If

    ' Depois disso, decide pelo que está aberto
    Dim doc As Object, i As Long, nRev As Long
    Set doc = swApp.ActiveDoc
    If doc Is Nothing Then
        For i = 0 To nAcervo - 1
            If acervo(i).revisado Then nRev = nRev + 1
        Next i
        MsgBox "Abra uma PEÇA para gerar o desenho dela," & vbCrLf & _
               "ou um DESENHO já revisado para a macro aprender com ele." & vbCrLf & vbCrLf & _
               "Acervo: " & nAcervo & " desenhos (" & nRev & " aprendidos com revisões).", vbInformation
    ElseIf doc.GetType = DOC_DRAWING Then
        If MsgBox("Aprender com este desenho?" & vbCrLf & vbCrLf & _
                  "Só confirme se ele já foi revisado e está correto.", vbYesNo + vbQuestion) = vbYes Then Aprender
    Else
        Gerar
    End If
End Sub

' --------------------------------------------------------------------- 1) indexar
Private Sub Indexar()
    Dim sh As Object, fld As Object, lista As New Collection, c As Variant
    Dim ok As Long, falhas As String
    Set sh = CreateObject("Shell.Application")
    Set fld = sh.BrowseForFolder(0, "Escolha a pasta com os desenhos (.SLDDRW)", 0)
    If fld Is Nothing Then Exit Sub

    ListarDesenhos fld.Self.Path, lista
    If lista.Count = 0 Then MsgBox "Nenhum .SLDDRW nessa pasta.": Exit Sub
    If MsgBox(lista.Count & " desenhos encontrados. Indexar agora? Pode demorar alguns minutos.", _
              vbYesNo + vbQuestion) = vbNo Then Exit Sub

    CarregarAcervo
    For Each c In lista
        If IndexarUm(CStr(c)) Then
            ok = ok + 1
            If ok Mod 20 = 0 Then SalvarAcervo
        Else
            falhas = falhas & fso.GetFileName(CStr(c)) & vbCrLf
        End If
    Next c
    SalvarAcervo
    MsgBox ok & " desenho(s) indexado(s). Acervo total: " & nAcervo & _
        IIf(falhas <> "", vbCrLf & vbCrLf & "Não consegui ler:" & vbCrLf & Left(falhas, 1500), "")
End Sub

Private Function IndexarUm(caminho As String) As Boolean
    On Error GoTo falha
    Dim doc As Object, md As Object, e As Long, w As Long, r As Registro, ns As Long, st As String
    Set doc = swApp.OpenDoc6(caminho, DOC_DRAWING, ABRIR_SILENCIOSO Or ABRIR_LEITURA, "", e, w)
    If doc Is Nothing Then Exit Function
    LerDesenho doc, r, ns, st
    swApp.CloseDoc doc.GetPathName

    r.desenho = caminho
    r.modelo = LocalizarModelo(r.modeloDes, fso.GetParentFolderName(caminho))
    If r.modelo = "" Then Exit Function
    Set md = swApp.OpenDoc6(r.modelo, TipoDoc(r.modelo), ABRIR_SILENCIOSO Or ABRIR_LEITURA, "", e, w)
    If md Is Nothing Then Exit Function
    Assinatura md, r
    swApp.CloseDoc md.GetPathName

    AdicionarAcervo r
    IndexarUm = True
    Exit Function
falha:
    IndexarUm = False
End Function

' --------------------------------------------------------------------- 3) gerar
Private Sub Gerar()
    Dim doc As Object, nova As Registro, ref As Registro, idx() As Long, dist() As Double
    Dim caminhoModelo As String, destino As String, antigo As String, sim As Long
    Dim dr As Object, sh As Object, p As Variant, e As Long, w As Long
    Dim ajustes As String, pend As String, fator As Double, num As Double, den As Double
    Dim g As Registro, ns As Long, soltasTxt As String, novidades As String

    Set doc = PecaAtiva()
    If doc Is Nothing Then Exit Sub
    caminhoModelo = doc.GetPathName
    CarregarAcervo
    If nAcervo = 0 Then MsgBox "Acervo vazio. Rode a opção 1 primeiro.": Exit Sub

    Assinatura doc, nova
    Ranking nova, idx, dist
    ref = acervo(idx(0))
    sim = CLng(100 * Exp(-dist(0)))

    ' Copia o desenho de referência e troca o modelo
    destino = fso.BuildPath(fso.GetParentFolderName(caminhoModelo), fso.GetBaseName(caminhoModelo) & ".SLDDRW")
    If fso.FileExists(destino) Then _
        destino = fso.BuildPath(fso.GetParentFolderName(caminhoModelo), fso.GetBaseName(caminhoModelo) & "_auto.SLDDRW")
    fso.CopyFile ref.desenho, destino, True
    fso.GetFile(destino).Attributes = 0          ' tira o "somente leitura", se houver
    antigo = ref.modeloDes
    If antigo = "" Then antigo = ref.modelo
    If Not swApp.ReplaceReferencedDocument(destino, antigo, caminhoModelo) Then
        pend = pend & "- O SolidWorks não confirmou a troca do modelo: confira se o desenho aponta para a peça nova." & vbCrLf
    End If

    Set dr = swApp.OpenDoc6(destino, DOC_DRAWING, ABRIR_SILENCIOSO, "", e, w)
    If dr Is Nothing Then MsgBox "Não consegui abrir " & destino: Exit Sub
    dr.ForceRebuild3 False
    Set sh = dr.GetCurrentSheet
    p = sh.GetProperties2

    ' Mudou, mas sabe lidar: escala
    fator = nova.d2 / IIf(ref.d2 < 0.000001, 0.000001, ref.d2)
    If fator > 1.15 Or fator < 0.6 Then
        EscalaIdeal ref.esc1, ref.esc2, fator, num, den
        On Error Resume Next
        Err.Clear
        sh.SetScale num, den, CBool(p(4)), False
        If Err.Number = 0 Then
            ajustes = ajustes & "- Escala da folha: " & ref.esc1 & ":" & ref.esc2 & " -> " & num & ":" & den & _
                      " (peça " & Format(fator, "0.00") & "x o tamanho da referência)" & vbCrLf
        Else
            pend = pend & "- Peça " & Format(fator, "0.00") & "x o tamanho da referência: use escala " & num & ":" & den & vbCrLf
        End If
        On Error GoTo 0
        dr.ForceRebuild3 False
    End If

    ' Cotas que ficaram soltas
    LerDesenho dr, g, ns, soltasTxt
    pend = pend & soltasTxt

    ' Mudou e é novidade: avisa, não inventa
    Dim dn As Object, drf As Object, k As Variant, ex As String
    Set dn = DicRecursos(nova.recursos)
    Set drf = DicRecursos(ref.recursos)
    For Each k In dn.Keys
        If dn(k) > drf(k) Then
            novidades = novidades & ";" & k
            pend = pend & "- Recurso novo '" & k & "' (+" & (dn(k) - drf(k)) & ") que a referência não tinha: falta vista/cota"
            ex = ResolvidoAntes(CStr(k))
            If ex <> "" Then pend = pend & ". Já foi resolvido em: " & fso.GetFileName(ex)
            pend = pend & vbCrLf
        End If
    Next k
    For Each k In drf.Keys
        If drf(k) > dn(k) Then
            pend = pend & "- Recurso '" & k & "' (-" & (drf(k) - dn(k)) & ") existia na referência e sumiu: confira cotas e notas" & vbCrLf
        End If
    Next k

    ' Nota de pendências dentro do desenho
    If pend <> "" Then
        On Error Resume Next
        Dim nota As Object
        Set nota = dr.InsertNote("PENDÊNCIAS (gerado automaticamente - apagar após revisar):" & vbCrLf & pend)
        If Not nota Is Nothing Then nota.GetAnnotation.SetPosition2 0.02, p(6) - 0.02, 0
        On Error GoTo 0
    End If
    dr.Save3 1, e, w

    ' Relatório e histórico
    Dim ts As Object
    Set ts = fso.CreateTextFile(fso.BuildPath(fso.GetParentFolderName(destino), fso.GetBaseName(destino) & ".pendencias.txt"), True, True)
    ts.WriteLine "Desenho: " & destino
    ts.WriteLine "Referência: " & ref.desenho & " (" & sim & "%)"
    ts.WriteLine ""
    ts.WriteLine "AJUSTES FEITOS:" & vbCrLf & IIf(ajustes = "", "- nenhum" & vbCrLf, ajustes)
    ts.WriteLine "PENDÊNCIAS:" & vbCrLf & IIf(pend = "", "- nenhuma", pend)
    ts.Close

    AnexarHistorico Join(Array(destino, ref.desenho, CStr(sim), N(g.esc1), N(g.esc2), CStr(g.nVistas), _
        CStr(g.nCotas), CStr(g.papel), novidades & ";", "0", ""), vbTab)

    MsgBox "Desenho gerado a partir de " & fso.GetFileName(ref.desenho) & " (" & sim & "% parecido)." & vbCrLf & vbCrLf & _
        "AJUSTES:" & vbCrLf & IIf(ajustes = "", "- nenhum" & vbCrLf, ajustes) & vbCrLf & _
        "PENDÊNCIAS:" & vbCrLf & IIf(pend = "", "- nenhuma", Left(pend, 1500))
End Sub

' --------------------------------------------------------------------- 4) aprender
Private Sub Aprender()
    Dim dr As Object, md As Object, r As Registro, ns As Long, st As String, caminho As String
    Dim e As Long, w As Long, linhas As Collection, i As Long, c As Variant, corr As String, achou As Long

    Set dr = swApp.ActiveDoc
    If dr Is Nothing Then MsgBox "Abra o desenho revisado primeiro.": Exit Sub
    If dr.GetType <> DOC_DRAWING Then MsgBox "Para aprender, o documento ativo precisa ser um desenho.": Exit Sub
    caminho = dr.GetPathName
    dr.ForceRebuild3 False
    LerDesenho dr, r, ns, st
    r.desenho = caminho
    r.revisado = True
    r.modelo = LocalizarModelo(r.modeloDes, fso.GetParentFolderName(caminho))
    If r.modelo = "" Then MsgBox "Não achei o modelo 3D deste desenho.": Exit Sub

    Set md = ModeloDoDesenho(dr)
    If md Is Nothing Then Set md = swApp.OpenDoc6(r.modelo, TipoDoc(r.modelo), ABRIR_SILENCIOSO, "", e, w)
    Assinatura md, r

    ' Compara com o que o programa gerou
    Set linhas = LerLinhas(pasta & "historico.txt")
    For i = linhas.Count To 1 Step -1
        c = Split(linhas(i), vbTab)
        If LCase(c(0)) = LCase(caminho) Then achou = i: Exit For
    Next i
    If achou > 0 Then
        c = Split(linhas(achou), vbTab)
        If Val(c(3)) <> r.esc1 Or Val(c(4)) <> r.esc2 Then corr = corr & "escala " & c(3) & ":" & c(4) & " -> " & r.esc1 & ":" & r.esc2 & "; "
        If Val(c(5)) <> r.nVistas Then corr = corr & "vistas " & c(5) & " -> " & r.nVistas & "; "
        If Val(c(6)) <> r.nCotas Then corr = corr & "cotas " & c(6) & " -> " & r.nCotas & "; "
        If Val(c(7)) <> r.papel Then corr = corr & "formato da folha alterado; "
        c(9) = "1"
        c(10) = corr
        linhas.Add Join(c, vbTab), After:=achou
        linhas.Remove achou
        GravarLinhas pasta & "historico.txt", linhas
    End If

    CarregarAcervo
    AdicionarAcervo r
    SalvarAcervo
    MsgBox fso.GetFileName(caminho) & " entrou no acervo como exemplo revisado." & vbCrLf & vbCrLf & _
        IIf(achou > 0, "Correções do projetista: " & IIf(corr = "", "nenhuma", corr), "(Este desenho não foi gerado pela macro.)") & _
        IIf(ns > 0, vbCrLf & vbCrLf & "Atenção: ainda há " & ns & " cota(s) solta(s).", "")
End Sub

' --------------------------------------------------------------------- leitura da peça e do desenho
Private Sub Assinatura(doc As Object, r As Registro)
    Dim caixa As Variant, d(2) As Double, i As Long, j As Long, t As Double
    If doc.GetType = DOC_PART Then caixa = doc.GetPartBox(True) Else caixa = doc.GetBox(0)
    For i = 0 To 2
        d(i) = Abs(caixa(i + 3) - caixa(i)) * 1000
    Next i
    For i = 0 To 1
        For j = i + 1 To 2
            If d(j) < d(i) Then t = d(i): d(i) = d(j): d(j) = t
        Next j
    Next i
    r.d0 = d(0): r.d1 = d(1): r.d2 = d(2)

    Dim mp As Object
    On Error Resume Next
    Set mp = doc.Extension.CreateMassProperty
    If Not mp Is Nothing Then r.volume = mp.Volume * 1000000000#: r.area = mp.SurfaceArea * 1000000#
    On Error GoTo 0

    Dim dic As Object, f As Object, tn As String, k As Variant, s As String
    Set dic = CreateObject("Scripting.Dictionary")
    Set f = doc.FirstFeature
    Do While Not f Is Nothing
        tn = f.GetTypeName2
        If InStr(IGNORAR, "|" & tn & "|") = 0 And Right(tn, 6) <> "Folder" Then dic(tn) = dic(tn) + 1
        Set f = f.GetNextFeature
    Loop
    For Each k In dic.Keys
        s = s & k & ":" & dic(k) & ";"
    Next k
    r.recursos = s
End Sub

Private Sub LerDesenho(doc As Object, r As Registro, nSoltas As Long, soltasTxt As String)
    Dim sh As Object, p As Variant, v As Object, dd As Object, ann As Object, cv As Long, sv As Long
    Set sh = doc.GetCurrentSheet
    p = sh.GetProperties2
    r.papel = p(0): r.esc1 = p(2): r.esc2 = p(3)
    r.nVistas = 0: r.nCotas = 0: nSoltas = 0: soltasTxt = ""

    Set v = doc.GetFirstView               ' a primeira "vista" é a própria folha
    Set v = v.GetNextView
    Do While Not v Is Nothing
        r.nVistas = r.nVistas + 1
        If r.modeloDes = "" Then r.modeloDes = v.GetReferencedModelName
        cv = 0: sv = 0
        Set dd = v.GetFirstDisplayDimension5
        Do While Not dd Is Nothing
            cv = cv + 1
            Set ann = dd.GetAnnotation
            If Not ann Is Nothing Then
                If ann.IsDangling Then sv = sv + 1
            End If
            Set dd = dd.GetNext5
        Loop
        r.nCotas = r.nCotas + cv
        If sv > 0 Then
            nSoltas = nSoltas + sv
            soltasTxt = soltasTxt & "- Vista '" & v.GetName2 & "': " & sv & " cota(s) solta(s) (a geometria mudou; refazer ou apagar)" & vbCrLf
        End If
        Set v = v.GetNextView
    Loop
End Sub

Private Function ModeloDoDesenho(dr As Object) As Object
    On Error Resume Next
    Dim v As Object
    Set v = dr.GetFirstView
    Set v = v.GetNextView
    If Not v Is Nothing Then Set ModeloDoDesenho = v.ReferencedDocument
End Function

Private Function PecaAtiva() As Object
    Dim doc As Object
    Set doc = swApp.ActiveDoc
    If doc Is Nothing Then MsgBox "Abra a peça primeiro.": Exit Function
    If doc.GetType = DOC_DRAWING Then MsgBox "Abra a peça (ou montagem), não o desenho.": Exit Function
    If doc.GetPathName = "" Then MsgBox "Salve a peça antes de rodar a macro.": Exit Function
    Set PecaAtiva = doc
End Function

Private Function TipoDoc(caminho As String) As Long
    If LCase(fso.GetExtensionName(caminho)) = "sldasm" Then TipoDoc = DOC_ASSEMBLY Else TipoDoc = DOC_PART
End Function

' --------------------------------------------------------------------- comparação
Private Function DicRecursos(s As String) As Object
    Dim d As Object, partes As Variant, x As Variant, kv As Variant
    Set d = CreateObject("Scripting.Dictionary")
    partes = Split(s, ";")
    For Each x In partes
        If InStr(x, ":") > 0 Then
            kv = Split(x, ":")
            d(kv(0)) = Val(kv(1))
        End If
    Next x
    Set DicRecursos = d
End Function

Private Function Distancia(a As Registro, b As Registro) As Double
    Dim geo As Double, vol As Double, dif As Double, tot As Double, k As Variant
    Dim da As Object, db As Object
    geo = (Abs(Log((a.d0 + 1) / (b.d0 + 1))) + Abs(Log((a.d1 + 1) / (b.d1 + 1))) + Abs(Log((a.d2 + 1) / (b.d2 + 1)))) / 3
    vol = Abs(Log((a.volume + 1) / (b.volume + 1)))
    Set da = DicRecursos(a.recursos)
    Set db = DicRecursos(b.recursos)
    For Each k In da.Keys
        tot = tot + da(k)
        If db.Exists(k) Then dif = dif + Abs(da(k) - db(k)) Else dif = dif + da(k)
    Next k
    For Each k In db.Keys
        tot = tot + db(k)
        If Not da.Exists(k) Then dif = dif + db(k)
    Next k
    Distancia = 1 * geo + 0.5 * vol + 1.5 * dif / (tot + 1)
    If b.revisado Then Distancia = Distancia - 0.05     ' desenhos revisados valem um pouco mais
    If Distancia < 0 Then Distancia = 0
End Function

Private Sub Ranking(r As Registro, idx() As Long, dist() As Double)
    Dim i As Long, j As Long, ti As Long, td As Double
    ReDim idx(nAcervo - 1): ReDim dist(nAcervo - 1)
    For i = 0 To nAcervo - 1
        idx(i) = i
        dist(i) = Distancia(r, acervo(i))
    Next i
    For i = 0 To nAcervo - 2                 ' ordena só os 5 primeiros
        If i > 4 Then Exit For
        For j = i + 1 To nAcervo - 1
            If dist(j) < dist(i) Then
                td = dist(i): dist(i) = dist(j): dist(j) = td
                ti = idx(i): idx(i) = idx(j): idx(j) = ti
            End If
        Next j
    Next i
End Sub

Private Sub EscalaIdeal(e1 As Double, e2 As Double, fator As Double, num As Double, den As Double)
    Dim nums As Variant, dens As Variant, alvo As Double, i As Long
    nums = Array(10, 5, 2, 1, 1, 2, 1, 1, 1, 1)
    dens = Array(1, 1, 1, 1, 2, 5, 5, 10, 20, 50)
    alvo = (e1 / e2) / fator
    For i = 0 To UBound(nums)
        If nums(i) / dens(i) <= alvo * 1.001 Then num = nums(i): den = dens(i): Exit Sub
    Next i
    num = 1: den = 50
End Sub

Private Function ResolvidoAntes(tipo As String) As String
    Dim linhas As Collection, i As Long, c As Variant
    Set linhas = LerLinhas(pasta & "historico.txt")
    For i = linhas.Count To 1 Step -1
        c = Split(linhas(i), vbTab)
        If UBound(c) >= 9 Then
            If c(9) = "1" And InStr(c(8), ";" & tipo & ";") > 0 Then ResolvidoAntes = c(0): Exit Function
        End If
    Next i
End Function

' --------------------------------------------------------------------- arquivos
Private Sub ListarDesenhos(caminho As String, lista As Collection)
    Dim f As Object, sub_ As Object
    For Each f In fso.GetFolder(caminho).Files
        If LCase(fso.GetExtensionName(f.Path)) = "slddrw" And Left(f.Name, 2) <> "~$" Then lista.Add f.Path
    Next f
    For Each sub_ In fso.GetFolder(caminho).SubFolders
        ListarDesenhos sub_.Path, lista
    Next sub_
End Sub

Private Function LocalizarModelo(salvo As String, pastaDesenho As String) As String
    If salvo = "" Then Exit Function
    If fso.FileExists(salvo) Then LocalizarModelo = salvo: Exit Function
    LocalizarModelo = BuscarArquivo(pastaDesenho, fso.GetFileName(salvo))
End Function

Private Function BuscarArquivo(caminho As String, nome As String) As String
    Dim sub_ As Object
    If fso.FileExists(fso.BuildPath(caminho, nome)) Then BuscarArquivo = fso.BuildPath(caminho, nome): Exit Function
    For Each sub_ In fso.GetFolder(caminho).SubFolders
        BuscarArquivo = BuscarArquivo(sub_.Path, nome)
        If BuscarArquivo <> "" Then Exit Function
    Next sub_
End Function

Private Function N(ByVal x As Double) As String
    N = Trim(Str(x))                         ' sempre com ponto decimal
End Function

Private Function ParaLinha(r As Registro) As String
    ParaLinha = Join(Array(r.desenho, r.modeloDes, r.modelo, IIf(r.revisado, "1", "0"), N(r.d0), N(r.d1), N(r.d2), _
        N(r.volume), N(r.area), r.recursos, N(r.esc1), N(r.esc2), CStr(r.papel), CStr(r.nVistas), CStr(r.nCotas)), vbTab)
End Function

Private Function DeLinha(s As String, r As Registro) As Boolean
    Dim c As Variant
    c = Split(s, vbTab)
    If UBound(c) < 14 Then Exit Function
    r.desenho = c(0): r.modeloDes = c(1): r.modelo = c(2): r.revisado = (c(3) = "1")
    r.d0 = Val(c(4)): r.d1 = Val(c(5)): r.d2 = Val(c(6)): r.volume = Val(c(7)): r.area = Val(c(8))
    r.recursos = c(9): r.esc1 = Val(c(10)): r.esc2 = Val(c(11))
    r.papel = Val(c(12)): r.nVistas = Val(c(13)): r.nCotas = Val(c(14))
    DeLinha = True
End Function

Private Sub CarregarAcervo()
    Dim linhas As Collection, x As Variant, r As Registro
    nAcervo = 0
    ReDim acervo(0)
    Set linhas = LerLinhas(pasta & "acervo.txt")
    For Each x In linhas
        If DeLinha(CStr(x), r) Then
            ReDim Preserve acervo(nAcervo)
            acervo(nAcervo) = r
            nAcervo = nAcervo + 1
        End If
    Next x
End Sub

Private Sub AdicionarAcervo(r As Registro)
    Dim i As Long
    For i = 0 To nAcervo - 1
        If LCase(acervo(i).desenho) = LCase(r.desenho) Then acervo(i) = r: Exit Sub
    Next i
    ReDim Preserve acervo(nAcervo)
    acervo(nAcervo) = r
    nAcervo = nAcervo + 1
End Sub

Private Sub SalvarAcervo()
    Dim linhas As New Collection, i As Long
    For i = 0 To nAcervo - 1
        linhas.Add ParaLinha(acervo(i))
    Next i
    GravarLinhas pasta & "acervo.txt", linhas
End Sub

Private Sub AnexarHistorico(linha As String)
    Dim linhas As Collection
    Set linhas = LerLinhas(pasta & "historico.txt")
    linhas.Add linha
    GravarLinhas pasta & "historico.txt", linhas
End Sub

Private Function LerLinhas(arq As String) As Collection
    Dim col As New Collection, ts As Object, s As String
    If fso.FileExists(arq) Then
        Set ts = fso.OpenTextFile(arq, 1, False, -1)
        Do While Not ts.AtEndOfStream
            s = ts.ReadLine
            If s <> "" Then col.Add s
        Loop
        ts.Close
    End If
    Set LerLinhas = col
End Function

Private Sub GravarLinhas(arq As String, linhas As Collection)
    Dim ts As Object, x As Variant
    Set ts = fso.CreateTextFile(arq, True, True)
    For Each x In linhas
        ts.WriteLine x
    Next x
    ts.Close
End Sub
