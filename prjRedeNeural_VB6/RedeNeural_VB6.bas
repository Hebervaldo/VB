Attribute VB_Name = "Rede_Neural_VB6"
Option Explicit

'do declare these variables you need to add a reference
'to the microsoft excel 'xx' object library.

'you need two text boxes and two command buttons
'on the form, an excel file in c:\book1.xls

Public xl As New Excel.Application
Public xlwbook As Excel.Workbook
' Public xlsheet As Excel.Worksheet

Public Endereco_Arquivo As String
Public Planilha As String

Private Declare Sub Sleep Lib "kernel32" (ByVal Milliseconds As Long)

Const MININT As Integer = -(2 ^ 15)

Const MAXINT As Integer = (2 ^ 15) - 1

Const MINLNG As Long = -(2 ^ 31)

Const MAXLNG As Long = (2 ^ 31) - 1

Const MINNEGDBL As Double = -1.79769313486231E+308

Const MAXNEGDBL As Double = -4.94065645841247E-324
 
Const MINPOSDBL As Double = 4.94065645841247E-324

Const MAXPOSDBL As Double = 1.79769313486231E+308

Private tempoInicial As Double

Private tempoIntermediario As Double

Private tempoFinal As Double

Private TipoSaida As Integer

Private TipoErro As Integer

Private TipoDeltaS As Integer

Private i As Integer

Private j As Integer

Private k As Integer

Private p As Integer

Private np As Integer

Private op As Integer

Private epoca As Long

Private numPadroes As Integer

Private numEntrada As Integer

Private numEscondida As Integer

Private numSaida As Integer

Private numIteracoes As Long

Private modEpocaDisplay As Integer

' Private ranpad(NUMEROPADROES) As Integer

Private ranpad() As Integer

' Private entrada(NUMEROPADROES + 1, NUMEROENTRADAS) As Double

Private entrada() As Double

' Private target(NUMEROPADROES + 1, NUMEROSAIDAS) As Double

Private target() As Double

' Private SomaEscondida(NUMEROPADROES + 1, NUMEROESCONDIDA) As Double

Private SomaEscondida() As Double

' Private W12(NUMEROENTRADAS + 1, NUMEROESCONDIDA) As Double

Private W12() As Double

' Private Escondida(NUMEROPADROES + 1, NUMEROESCONDIDA) As Double

Private Escondida As Variant

' Private SomaSaida(NUMEROPADROES + 1, NUMEROSAIDAS) As Double

Private SomaSaida() As Double

' Private W23(NUMEROESCONDIDA + 1, NUMEROSAIDAS) As Double

Private W23() As Double

' Private Saida(NUMEROPADROES + 1, NUMEROSAIDAS) As Double

Private Saida() As Double

' Private DeltaS(NUMEROSAIDAS) As Double

Private DeltaS() As Double

' Private somaDWS(NUMEROESCONDIDA) As Double

Private somaDWS() As Double

' Private DeltaE(NUMEROESCONDIDA) As Double

Private DeltaE() As Double

' Private DeltaW12(NUMEROENTRADAS + 1, NUMEROESCONDIDA) As Double

Private DeltaW12() As Double

' Private DeltaW23(NUMEROESCONDIDA + 1, NUMEROSAIDAS) As Double

Private DeltaW23() As Double

Private Erro As Double

Private eta As Double

Private alpha As Double

Private wmax As Double

Private ErroLimite As Double

Private minimoValorEntrada As Double

Private maximoValorEntrada As Double

Private minimoValorAlvo As Double

Private maximoValorAlvo As Double

Property Get getNumeroMaximoColuna(Planilha As String) As Long
    Dim Retorno As Long
    
   ' intCols = Sheet9.UsedRange.Columns.Count
   
   If xl.Application.WorksheetFunction.CountA(xlwbook.Sheets(Planilha).Cells) <> 0 Then
        Retorno = xlwbook.Sheets(Planilha).Cells.Find(What:="*", _
                    After:=xlwbook.Sheets(Planilha).Range("A1"), _
                    Lookat:=xlPart, _
                    LookIn:=xlFormulas, _
                    SearchOrder:=xlByColumns, _
                    SearchDirection:=xlPrevious, _
                    MatchCase:=False).Column
    Else
        Retorno = 1
    End If
    
    getNumeroMaximoColuna = Retorno
End Property

Property Get getNumeroMaximoLinha(Planilha As String) As Long
    Dim Retorno As Long
    
   ' intRows = Sheet9.UsedRange.Rows.Count
    
    If xl.Application.WorksheetFunction.CountA(xlwbook.Sheets(Planilha).Cells) <> 0 Then
        Retorno = xlwbook.Sheets(Planilha).Cells.Find(What:="*", _
                    After:=xlwbook.Sheets(Planilha).Range("A1"), _
                    Lookat:=xlPart, _
                    LookIn:=xlFormulas, _
                    SearchOrder:=xlByRows, _
                    SearchDirection:=xlPrevious, _
                    MatchCase:=False).Row
    Else
        Retorno = 1
    End If
    
    getNumeroMaximoLinha = Retorno
End Property

Private Function mtdGerarPlanilhaMatriz(Planilha As String, coluna As Integer, linha As Integer, comprimento As Integer, minimoValor As Double, maximoValor As Double) As Double()
    Dim i As Integer
    Dim j As Integer

    Dim Matriz() As Double

    minimoValor = MAXPOSDBL
    maximoValor = MINNEGDBL

    coluna = getNumeroMaximoColuna(Planilha)
    linha = getNumeroMaximoLinha(Planilha)
    
    ReDim Matriz(1 To linha, 1 To coluna)

    For i = 1 To linha Step 1
        For j = 1 To coluna Step 1
            Matriz(i, j) = xlwbook.Sheets(Planilha).Cells(i, j).Value
            
            If minimoValor >= Matriz(i, j) Then
                minimoValor = Matriz(i, j)
            Else
                maximoValor = Matriz(i, j)
            End If
        Next j
    Next i

    mtdGerarPlanilhaMatriz = Matriz
End Function

Private Sub mtdGerarVetorMatriz()
    ReDim ranpad(0 To numPadroes) As Integer
    
    ReDim SomaEscondida(0 To numPadroes, 0 To numEscondida) As Double

    ReDim W12(0 To numEntrada, 0 To numEscondida) As Double
    
    ReDim Escondida(0 To numPadroes, 0 To numEscondida) As Double

    ReDim SomaSaida(0 To numPadroes, 0 To numSaida) As Double
    
    ReDim W23(0 To numEscondida, 0 To numSaida) As Double
    
    ReDim Saida(0 To numPadroes, 0 To numSaida) As Double
    
    ReDim DeltaS(0 To numSaida) As Double
    
    ReDim somaDWS(0 To numEscondida) As Double
    
    ReDim DeltaE(0 To numEscondida) As Double

    ReDim DeltaW12(0 To numEntrada, 0 To numEscondida) As Double

    ReDim DeltaW23(0 To numEscondida, 0 To numSaida) As Double
End Sub

Private Sub mtdDestruirVetorMatriz()
    Erase ranpad
    
    Erase entrada

    Erase target
    
    Erase SomaEscondida

    Erase W12

    Erase Escondida

    Erase SomaSaida

    Erase W23

    Erase Saida

    Erase DeltaS

    Erase somaDWS

    Erase DeltaE

    Erase DeltaW12

    Erase DeltaW23
End Sub

Private Sub mtdObterEntradasTreinamento()
    Dim coluna As Integer
    Dim linha As Integer
    Dim comprimento As Integer
    
    entrada = mtdGerarPlanilhaMatriz("Entradas_Treinamento", coluna, linha, comprimento, minimoValorEntrada, maximoValorEntrada)
    
    numEntrada = coluna
    numPadroes = linha
End Sub

Private Sub mtdObterEntradasExecucao()
    Dim coluna As Integer
    Dim linha As Integer
    Dim comprimento As Integer
    
    entrada = mtdGerarPlanilhaMatriz("Entradas_Teste", coluna, linha, comprimento, minimoValorEntrada, maximoValorEntrada)
    
    numEntrada = coluna
    numPadroes = linha
End Sub

Private Sub mtdObterAlvosTreinamento()
    Dim coluna As Integer
    Dim linha As Integer
    Dim comprimento As Integer
    
    target = mtdGerarPlanilhaMatriz("Target", coluna, linha, comprimento, minimoValorAlvo, maximoValorAlvo)
 
    numSaida = coluna
    numPadroes = linha
End Sub

Private Sub mtdZerarAlvosExecucao(linha As Integer)
    Dim coluna As Integer
    
    coluna = numSaida
    
    ReDim target(0 To linha, 0 To coluna) As Double
    
    For i = 1 To linha Step 1
        For j = 1 To coluna Step 1
            target(i, j) = 0
        Next
    Next
    
    numSaida = coluna
    numPadroes = linha
End Sub

Private Sub mtdExportarPesosW12()
    Dim Planilha As String
    
    Planilha = "PesosW12"
    
    Dim m As Integer
    Dim n As Integer
    
    For n = 0 To (numEscondida) Step 1
        For m = 0 To (numEntrada) Step 1
            xlwbook.Sheets(Planilha).Cells(n + 1, m + 1).Value = W12(m, n)
        Next
    Next
End Sub

Private Sub mtdExportarPesosW23()
    Dim Planilha As String
    
    Planilha = "PesosW23"
    
    Dim m As Integer
    Dim n As Integer
    
    For n = 0 To (numSaida) Step 1
        For m = 0 To (numEscondida) Step 1
            xlwbook.Sheets(Planilha).Cells(m + 1, n + 1).Value = W23(m, n)
        Next
    Next
End Sub

Private Sub mtdIniciarPesosW12()
    Dim Planilha As String
    
    Planilha = "PesosW12"
    
    Dim m As Integer
    Dim n As Integer
    
    For n = 0 To (numEscondida) Step 1
        For m = 0 To (numEntrada) Step 1
            W12(m, n) = xlwbook.Sheets(Planilha).Cells(n + 1, m + 1).Value
        Next
    Next
End Sub

Private Sub mtdIniciarPesosW23()
    Dim Planilha As String
    
    Planilha = "PesosW23"
    
    Dim m As Integer
    Dim n As Integer
    
    For n = 0 To (numSaida) Step 1
        For m = 0 To (numEscondida) Step 1
            W23(m, n) = xlwbook.Sheets(Planilha).Cells(m + 1, n + 1).Value
        Next
    Next
End Sub

Private Sub mtdEscreverSaida(TipoResultado As Integer)
    Dim Planilha As String
    
    tempoIntermediario = Timer
    
    Select Case TipoResultado
        Case 0
            xlwbook.Sheets("Parametros").Cells(3, 2).Value = Erro
            Planilha = "Resultados_Treinamento"
        Case 1
            xlwbook.Sheets("Parametros").Cells(3, 2).Value = Erro
            Planilha = "Resultados_Teste"
    End Select

    xlwbook.Sheets(Planilha).Cells(1, 1).Value = "NETWORK DATA"
    xlwbook.Sheets(Planilha).Cells(1, 2).Value = "Epoca"
    xlwbook.Sheets(Planilha).Cells(1, 3).Value = epoca
    xlwbook.Sheets(Planilha).Cells(1, 4).Value = "Neuronios"
    xlwbook.Sheets(Planilha).Cells(1, 5).Value = numEscondida
    xlwbook.Sheets(Planilha).Cells(1, 6).Value = "Iteracoes"
    xlwbook.Sheets(Planilha).Cells(1, 7).Value = numIteracoes
    xlwbook.Sheets(Planilha).Cells(1, 8).Value = "Erro"
    xlwbook.Sheets(Planilha).Cells(1, 9).Value = Erro
    xlwbook.Sheets(Planilha).Cells(1, 10).Value = "Tempo Execucao"
    xlwbook.Sheets(Planilha).Cells(1, 11).Value = CStr(tempoIntermediario - tempoInicial) & " (s)"
    
    xlwbook.Sheets(Planilha).Cells(3, 1).Value = "Pat:"
   
    For i = 1 To (numEntrada) Step 1
        xlwbook.Sheets(Planilha).Cells(3, i).Value = "Entrada" & i
    Next i

    For j = 1 To (numSaida) Step 1
        xlwbook.Sheets(Planilha).Cells(3, numEntrada + j).Value = "Alvo" & j
        xlwbook.Sheets(Planilha).Cells(3, numEntrada + numSaida + j).Value = "Saida" & j
    Next j
    
    For p = 1 To (numPadroes) Step 1
        xlwbook.Sheets(Planilha).Cells(3 + p, 1).Value = p
        
        For i = 1 To (numEntrada) Step 1
            xlwbook.Sheets(Planilha).Cells(3 + p, i).Value = entrada(p, i) * (maximoValorEntrada - minimoValorEntrada) + (minimoValorEntrada)
        Next i

        For k = 1 To (numSaida) Step 1
            xlwbook.Sheets(Planilha).Cells(3 + p, numEntrada + k).Value = target(p, k) * (maximoValorAlvo - minimoValorAlvo) + (minimoValorAlvo)
            xlwbook.Sheets(Planilha).Cells(3 + p, numEntrada + numSaida + k).Value = Saida(p, k) * (maximoValorAlvo - minimoValorAlvo) + (minimoValorAlvo)
        Next k
    Next p
End Sub

Private Function mtdTreinarRedeNeural() As Boolean
    Dim Retorno As Integer

    Dim Planilha As String
    Dim l As Long

    Retorno = False

    TipoSaida = 0
    TipoErro = 0
    TipoDeltaS = 0
    
    Call mtdObterEntradasTreinamento
    Call mtdObterAlvosTreinamento
    Call mtdGerarVetorMatriz

    For j = 1 To (numEscondida) Step 1
        ' Inicializa W12 e DeltaW12
        For i = 0 To (numEntrada) Step 1
            DeltaW12(i, j) = 0
            W12(i, j) = 2 * (Rnd - 0.5) * wmax
        Next i
    Next j

    For k = 1 To (numSaida) Step 1
        ' Inicializa W23 e DeltaW23
        For j = 0 To (numEscondida) Step 1
            DeltaW23(j, k) = 0
            W23(j, k) = 2 * (Rnd - 0.5) * wmax
        Next j
    Next k
    
    For epoca = 0 To (numIteracoes - 1) Step 1
        ' Faz a iteração da atualização dos pesos
        For p = 1 To (numPadroes) Step 1
            ' Randomiza a ordem dos indivíduos
            ranpad(p) = p
        Next p

        For p = 1 To (numPadroes) Step 1
            np = (p + Rnd * (numPadroes - p + 0))
            op = ranpad(p)
            ranpad(p) = ranpad(np)
            ranpad(np) = op
        Next p
        
        Erro = 0

        For np = 1 To (numPadroes) Step 1
            ' Repete para todos os padrões de treinamento
            p = ranpad(np)

            For j = 1 To (numEscondida) Step 1
                ' Computa as ativações da unidade escondida
                SomaEscondida(p, j) = W12(0, j)
                For i = 1 To (numEntrada) Step 1
                    SomaEscondida(p, j) = SomaEscondida(p, j) + entrada(p, i) * W12(i, j)
                Next i
                Escondida(p, j) = 1 / (1 + Exp(-SomaEscondida(p, j)))
            Next j

            For k = 1 To (numSaida) Step 1
                ' Computa as unidades de ativação da saída e erros
                SomaSaida(p, k) = W23(0, k)
                For j = 1 To (numEscondida) Step 1
                    SomaSaida(p, k) = SomaSaida(p, k) + Escondida(p, j) * W23(j, k)
                Next j

                Select Case (TipoSaida)
                    Case 0:
                        Saida(p, k) = 1 / (1 + Exp(-SomaSaida(p, k))) ' Sigmoidal SAIDAs
                    Case 1:
                        Saida(p, k) = SomaSaida(p, k) ' Linear SAIDAs
                End Select

                Select Case (TipoErro)
                    Case 0:
                        Erro = Erro + 0.5 * (target(p, k) - Saida(p, k)) * (target(p, k) - Saida(p, k)) ' SSE
                    Case 1:
                        Erro = Erro - (target(p, k) * Log(Saida(p, k)) + (1 - target(p, k)) * Log(1 - Saida(p, k))) ' Erro de Entropia Cruzada
                End Select

                Select Case (TipoDeltaS)
                    Case 0:
                        DeltaS(k) = (target(p, k) - Saida(p, k)) * Saida(p, k) * (1 - Saida(p, k)) ' Sigmoidal SAIDAs, SSE */
                    Case 1:
                        DeltaS(k) = target(p, k) - Saida(p, k) ' Sigmoidal SAIDAs, Cross-Entropy Erro
                    Case 2:
                        DeltaS(k) = target(p, k) - Saida(p, k) ' Linear SAIDAs, SSE
                End Select
            Next k

            For j = 1 To (numEscondida) Step 1
                ' Retropropagação de erros para a camada escondida
                somaDWS(j) = 0
                
                For k = 1 To (numSaida) Step 1
                    somaDWS(j) = somaDWS(j) + W23(j, k) * DeltaS(k)
                Next k
                
                DeltaE(j) = somaDWS(j) * Escondida(p, j) * (1# - Escondida(p, j))
            Next j

            For j = 1 To (numEscondida) Step 1
                ' Atualiza pesos w12
                DeltaW12(0, j) = eta * DeltaE(j) + alpha * DeltaW12(0, j)
                W12(0, j) = W12(0, j) + DeltaW12(0, j)
                
                For i = 1 To (numEntrada) Step 1
                    DeltaW12(i, j) = eta * entrada(p, i) * DeltaE(j) + alpha * DeltaW12(i, j)
                    W12(i, j) = W12(i, j) + DeltaW12(i, j)
                Next i
            Next j

            For k = 1 To (numSaida) Step 1
                ' Atualiza pesos W23
                DeltaW23(0, k) = eta * DeltaS(k) + alpha * DeltaW23(0, k)
                W23(0, k) = W23(0, k) + DeltaW23(0, k)
                For j = 1 To (numEscondida) Step 1
                    DeltaW23(j, k) = eta * Escondida(p, j) * DeltaS(k) + alpha * DeltaW23(j, k)
                    W23(j, k) = W23(j, k) + DeltaW23(j, k)
                Next j
            Next k
        Next np

        If epoca Mod modEpocaDisplay = 0 Or epoca = numIteracoes - 1 Then
            Planilha = "Erro_TreinamentoRedeNeural"
            
            tempoIntermediario = Timer
            
            l = l + 1
            
            xlwbook.Sheets(Planilha).Cells(l, 1).Value = "NETWORK DATA"
            xlwbook.Sheets(Planilha).Cells(l, 2).Value = "Epoca"
            xlwbook.Sheets(Planilha).Cells(l, 3).Value = epoca
            xlwbook.Sheets(Planilha).Cells(l, 4).Value = "Neuronios"
            xlwbook.Sheets(Planilha).Cells(l, 5).Value = numEscondida
            xlwbook.Sheets(Planilha).Cells(l, 6).Value = "Iteracoes"
            xlwbook.Sheets(Planilha).Cells(l, 7).Value = numIteracoes
            xlwbook.Sheets(Planilha).Cells(l, 8).Value = "Erro"
            xlwbook.Sheets(Planilha).Cells(l, 9).Value = Erro
            xlwbook.Sheets(Planilha).Cells(l, 10).Value = "Tempo Execucao"
            xlwbook.Sheets(Planilha).Cells(l, 11).Value = CStr(tempoIntermediario - tempoInicial) & " (s)"
        End If
        
        If Erro < ErroLimite Then
              Exit For  ' Para o aprendizado quando o erro convergir para o valor descrito
        End If
    Next epoca

    Call mtdExportarPesosW12
    Call mtdExportarPesosW23
    mtdEscreverSaida (0)
    Call mtdDestruirVetorMatriz
    Retorno = True

    mtdTreinarRedeNeural = Retorno
End Function

Private Function mtdExecutarRedeNeural() As Boolean
    Dim Retorno As Integer

    Dim Planilha As String
    Dim l As Long

    Retorno = False

    TipoSaida = 0
    TipoErro = 0
    TipoDeltaS = 0

    Call mtdObterEntradasExecucao
    Call mtdZerarAlvosExecucao(numPadroes)
    Call mtdGerarVetorMatriz
    Call mtdIniciarPesosW12
    Call mtdIniciarPesosW23

    For epoca = 0 To (numIteracoes - 1) Step 1
        ' Faz a iteração da atualização dos pesos
        For p = 1 To (numPadroes) Step 1
            ' Randomiza a ordem dos indivíduos
            ranpad(p) = p
        Next p
        
        For p = 1 To (numPadroes) Step 1
            np = (p + Rnd * (numPadroes - p + 0))
            op = ranpad(p)
            ranpad(p) = ranpad(np)
            ranpad(np) = op
        Next p
        
        Erro = 0
        
        For np = 1 To (numPadroes) Step 1
            ' Repete para todos os padrões de treinamento
            p = ranpad(np)
            
            For j = 1 To (numEscondida) Step 1
                ' Computa as ativações da unidade escondida
                SomaEscondida(p, j) = W12(0, j)
                For i = 1 To (numEntrada) Step 1
                    SomaEscondida(p, j) = SomaEscondida(p, j) + entrada(p, i) * W12(i, j)
                Next i
                Escondida(p, j) = 1 / (1 + Exp(-SomaEscondida(p, j)))
            Next j
            
            For k = 1 To (numSaida) Step 1
                ' Computa as unidades de ativação da saída e erros
                SomaSaida(p, k) = W23(0, k)
                For j = 1 To (numEscondida) Step 1
                    SomaSaida(p, k) = SomaSaida(p, k) + Escondida(p, j) * W23(j, k)
                Next j

                Select Case (TipoSaida)
                    Case 0:
                        Saida(p, k) = 1 / (1 + Exp(-SomaSaida(p, k))) ' Sigmoidal SAIDAs
                    Case 1:
                        Saida(p, k) = SomaSaida(p, k) ' Linear SAIDAs
                End Select

                Select Case (TipoErro)
                    Case 0:
                        Erro = Erro + 0.5 * (target(p, k) - Saida(p, k)) * (target(p, k) - Saida(p, k)) ' SSE
                    Case 1:
                        Erro = Erro - (target(p, k) * Log(Saida(p, k)) + (1# - target(p, k)) * Log(1# - Saida(p, k))) ' Erro de Entropia Cruzada
                End Select

                Select Case (TipoDeltaS)
                    Case 0:
                        DeltaS(k) = (target(p, k) - Saida(p, k)) * Saida(p, k) * (1# - Saida(p, k)) ' Sigmoidal SAIDAs, SSE */
                    Case 1:
                        DeltaS(k) = target(p, k) - Saida(p, k) ' Sigmoidal SAIDAs, Cross-Entropy Erro
                    Case 2:
                        DeltaS(k) = target(p, k) - Saida(p, k) ' Linear SAIDAs, SSE
                End Select
            Next k
            
            For j = 1 To (numEscondida) Step 1
                ' Retropropagação de erros para a camada escondida
                somaDWS(j) = 0
                
                For k = 1 To (numSaida) Step 1
                    somaDWS(j) = somaDWS(j) + W23(j, k) * DeltaS(k)
                Next k
                
                DeltaE(j) = somaDWS(j) * Escondida(p, j) * (1 - Escondida(p, j))
            Next j
            
            For j = 1 To (numEscondida) Step 1
                ' Atualiza pesos w12
                DeltaW12(0, j) = eta * DeltaE(j) + alpha * DeltaW12(0, j)
                W12(0, j) = W12(0, j) + DeltaW12(0, j)
                
                For i = 1 To (numEntrada) Step 1
                    DeltaW12(i, j) = eta * entrada(p, i) * DeltaE(j) + alpha * DeltaW12(i, j)
                    W12(i, j) = W12(i, j) + DeltaW12(i, j)
                Next i
            Next j
            
            For k = 1 To (numSaida) Step 1
                ' Atualiza pesos W23
                DeltaW23(0, k) = eta * DeltaS(k) + alpha * DeltaW23(0, k)
                W23(0, k) = W23(0, k) + DeltaW23(0, k)
                For j = 1 To (numEscondida) Step 1
                    DeltaW23(j, k) = eta * Escondida(p, j) * DeltaS(k) + alpha * DeltaW23(j, k)
                    W23(j, k) = W23(j, k) + DeltaW23(j, k)
                Next j
            Next k
        Next np

        If epoca Mod modEpocaDisplay = 0 Or epoca = numIteracoes - 1 Then
            Planilha = "Erro_ExecucaoRedeNeural"
            
            tempoIntermediario = Timer
            
            l = l + 1
            
            xlwbook.Sheets(Planilha).Cells(l, 1).Value = "NETWORK DATA"
            xlwbook.Sheets(Planilha).Cells(l, 2).Value = "Epoca"
            xlwbook.Sheets(Planilha).Cells(l, 3).Value = epoca
            xlwbook.Sheets(Planilha).Cells(l, 4).Value = "Neuronios"
            xlwbook.Sheets(Planilha).Cells(l, 5).Value = numEscondida
            xlwbook.Sheets(Planilha).Cells(l, 6).Value = "Iteracoes"
            xlwbook.Sheets(Planilha).Cells(l, 7).Value = numIteracoes
            xlwbook.Sheets(Planilha).Cells(l, 8).Value = "Erro"
            xlwbook.Sheets(Planilha).Cells(l, 9).Value = Erro
            xlwbook.Sheets(Planilha).Cells(l, 10).Value = "Tempo Execucao"
            xlwbook.Sheets(Planilha).Cells(l, 11).Value = CStr(tempoIntermediario - tempoInicial) & " (s)"
        End If
    Next epoca

    Call mtdEscreverSaida(1)
    Call mtdDestruirVetorMatriz
    Retorno = True
    
    mtdExecutarRedeNeural = Retorno
End Function

Public Function mtdTreinamentoRedeNeural() As String
    Dim Retorno As String

    Dim Planilha As String
    
    Planilha = "Parametros"
    
    Set xlwbook = xl.Workbooks.Open(Endereco_Arquivo)
    
    'the benifit of placing numbers in (row, col) is that you
    'can loop through different directions if required. I could
    'have used column names like "A1" 'etc.
    
    numEscondida = xlwbook.Sheets(Planilha).Cells(1, 2).Value
    numIteracoes = xlwbook.Sheets(Planilha).Cells(2, 2).Value
    ErroLimite = xlwbook.Sheets(Planilha).Cells(4, 2).Value
    
    eta = xlwbook.Sheets(Planilha).Cells(6, 2).Value
    alpha = xlwbook.Sheets(Planilha).Cells(7, 2).Value
    wmax = xlwbook.Sheets(Planilha).Cells(8, 2).Value
    
    modEpocaDisplay = xlwbook.Sheets(Planilha).Cells(10, 2).Value
    
    TipoSaida = xlwbook.Sheets(Planilha).Cells(12, 2).Value
    TipoErro = xlwbook.Sheets(Planilha).Cells(13, 2).Value
    TipoDeltaS = xlwbook.Sheets(Planilha).Cells(14, 2).Value
   
    tempoInicial = Timer
   
    ' Call mtdOtimizarExecucaoCodigo
    
    If mtdTreinarRedeNeural() Then
        MsgBox "Rede Neural treinada com sucesso.", vbOKOnly
    Else
        MsgBox "Ocorreram erros.", vbOKOnly
    End If
    
    ' Call mtdNormalizarExecucaoCodigo
    
    tempoFinal = Timer
    
    Retorno = xlwbook.Sheets("Resultados_Treinamento").Cells(1, 11).Value

    xlwbook.Save
    
    'don't forget to do this or you'll not be able to open
    'book1.xls again, untill you restart you pc.
    xl.ActiveWorkbook.Close False, Endereco_Arquivo
    xl.Quit
    
    mtdTreinamentoRedeNeural = Retorno
End Function

Public Function mtdExecucaoRedeNeural() As String
    Dim Retorno As String

    Dim Planilha As String
    
    Planilha = "Parametros"
    
    Set xlwbook = xl.Workbooks.Open(Endereco_Arquivo)
    
    'the benifit of placing numbers in (row, col) is that you
    'can loop through different directions if required. I could
    'have used column names like "A1" 'etc.
    
    numEscondida = xlwbook.Sheets(Planilha).Cells(1, 2).Value
    numIteracoes = xlwbook.Sheets(Planilha).Cells(2, 2).Value
    ErroLimite = xlwbook.Sheets(Planilha).Cells(4, 2).Value
    
    eta = xlwbook.Sheets(Planilha).Cells(6, 2).Value
    alpha = xlwbook.Sheets(Planilha).Cells(7, 2).Value
    wmax = xlwbook.Sheets(Planilha).Cells(8, 2).Value
    
    modEpocaDisplay = xlwbook.Sheets(Planilha).Cells(10, 2).Value
    
    TipoSaida = xlwbook.Sheets(Planilha).Cells(12, 2).Value
    TipoErro = xlwbook.Sheets(Planilha).Cells(13, 2).Value
    TipoDeltaS = xlwbook.Sheets(Planilha).Cells(14, 2).Value
  
    tempoInicial = Timer
    numIteracoes = 1
    
    ' Call mtdOtimizarExecucaoCodigo
    
    If mtdExecutarRedeNeural() Then
        MsgBox "Rede Neural executada com sucesso.", vbOKOnly
    Else
        MsgBox "Ocorreram erros.", vbOKOnly
    End If
    
    ' Call mtdNormalizarExecucaoCodigo
    
    tempoFinal = Timer
    
    Retorno = xlwbook.Sheets("Resultados_Teste").Cells(1, 11).Value

    xlwbook.Save
    
    'don't forget to do this or you'll not be able to open
    'book1.xls again, untill you restart you pc.
    xl.ActiveWorkbook.Close False, Endereco_Arquivo
    xl.Quit
    
    mtdExecucaoRedeNeural = Retorno
End Function
