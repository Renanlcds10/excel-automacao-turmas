Attribute VB_Name = "Módulo1"
Sub EnviarAluno()

    Dim wsOrigem As Worksheet, wsDestino As Worksheet
    Dim ultimaLinhaOrigem As Long, proximaDestino As Long
    Dim nomeAluno As String, amigoSorteado As String
    Dim escolhas As Range, i As Long
    Dim listaAmigos As Collection
    Dim temEscolha As String
    
    Set wsOrigem = Sheets("Escolhas_5ano")
    Set wsDestino = Sheets("turmas_6ano")
    
    ' Última linha onde foi digitado o nome na aba de escolhas
    ultimaLinhaOrigem = wsOrigem.Cells(wsOrigem.Rows.Count, "A").End(xlUp).Row
    
    nomeAluno = wsOrigem.Range("A" & ultimaLinhaOrigem).Value
    
    ' Evitar duplicado
    If WorksheetFunction.CountIf(wsDestino.Columns(1), nomeAluno) > 0 Then
        MsgBox "Este aluno já foi enviado!", vbInformation
        Exit Sub
    End If
    
    ' Próxima linha disponível na aba destino
    proximaDestino = wsDestino.Cells(wsDestino.Rows.Count, "A").End(xlUp).Row + 1
    
    ' Colar nome
    wsDestino.Range("A" & proximaDestino).Value = nomeAluno
    
    ' Definir turma fixa por enquanto (6A)
    wsDestino.Range("B" & proximaDestino).Value = "6A"
    
    ' Capturar escolhas (da coluna C até H — 6 escolhas)
    Set escolhas = wsOrigem.Range("C" & ultimaLinhaOrigem & ":H" & ultimaLinhaOrigem)
    
    Set listaAmigos = New Collection
    temEscolha = "Não"
    
    On Error Resume Next
    For i = 1 To escolhas.Cells.Count
        If escolhas.Cells(i).Value <> "" Then
            temEscolha = "Sim"
            listaAmigos.Add escolhas.Cells(i).Value
        End If
    Next i
    On Error GoTo 0
    
    ' Preencher "Garantiu Escolha"
    wsDestino.Range("C" & proximaDestino).Value = temEscolha
    
    ' Sortear amigo caso tenha
    If listaAmigos.Count > 0 Then
        Randomize
        amigoSorteado = listaAmigos(Int(Rnd * listaAmigos.Count) + 1)
        wsDestino.Range("D" & proximaDestino).Value = amigoSorteado
    End If
    
    MsgBox "Aluno enviado com sucesso!"
    
End Sub

