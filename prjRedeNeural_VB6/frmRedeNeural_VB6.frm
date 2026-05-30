VERSION 5.00
Begin VB.Form frmRedeNeural_VB6 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Rede Neural VB 6"
   ClientHeight    =   8325
   ClientLeft      =   45
   ClientTop       =   390
   ClientWidth     =   11910
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8325
   ScaleWidth      =   11910
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtTempoExecucao 
      Height          =   375
      Left            =   6840
      TabIndex        =   31
      Top             =   2880
      Width           =   3015
   End
   Begin VB.TextBox txtTempoTreinamento 
      Height          =   375
      Left            =   6840
      TabIndex        =   30
      Top             =   2280
      Width           =   3015
   End
   Begin VB.CommandButton btnObterParametros 
      Caption         =   "Obter"
      Height          =   300
      Left            =   5160
      TabIndex        =   26
      Top             =   600
      Width           =   1600
   End
   Begin VB.CommandButton btnAjustarParametros 
      Caption         =   "Ajustar"
      Height          =   300
      Left            =   5160
      TabIndex        =   25
      Top             =   120
      Width           =   1600
   End
   Begin VB.TextBox txtTipoDeltaS 
      Height          =   375
      Left            =   1920
      TabIndex        =   24
      Top             =   7080
      Width           =   3015
   End
   Begin VB.TextBox txtTipoErro 
      Height          =   375
      Left            =   1920
      TabIndex        =   23
      Top             =   6480
      Width           =   3015
   End
   Begin VB.TextBox txtTipoSaida 
      Height          =   375
      Left            =   1920
      TabIndex        =   22
      Top             =   5880
      Width           =   3015
   End
   Begin VB.TextBox txtEpocaDisplay 
      Height          =   375
      Left            =   1920
      TabIndex        =   21
      Top             =   5280
      Width           =   3015
   End
   Begin VB.TextBox txtWmax 
      Height          =   375
      Left            =   1920
      TabIndex        =   20
      Top             =   4680
      Width           =   3015
   End
   Begin VB.TextBox txtAlpha 
      Height          =   375
      Left            =   1920
      TabIndex        =   19
      Top             =   4080
      Width           =   3015
   End
   Begin VB.TextBox txtEta 
      Height          =   375
      Left            =   1920
      TabIndex        =   18
      Top             =   3480
      Width           =   3015
   End
   Begin VB.TextBox txtErroLimite 
      Height          =   375
      Left            =   1920
      TabIndex        =   12
      Top             =   2880
      Width           =   3015
   End
   Begin VB.TextBox txtErro 
      Height          =   375
      Left            =   1920
      TabIndex        =   11
      Top             =   2280
      Width           =   3015
   End
   Begin VB.TextBox txtIterecoes 
      Height          =   375
      Left            =   1920
      TabIndex        =   6
      Top             =   1680
      Width           =   3015
   End
   Begin VB.TextBox txtNumeroNeuronios 
      Height          =   375
      Left            =   1920
      TabIndex        =   3
      Top             =   1080
      Width           =   3015
   End
   Begin VB.TextBox txtEnderecoNomeArquivo 
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   480
      Width           =   4815
   End
   Begin VB.CommandButton btnExecutarRedeNeural 
      Caption         =   "Executar"
      Height          =   300
      Left            =   5160
      TabIndex        =   1
      Top             =   1560
      Width           =   1600
   End
   Begin VB.CommandButton btnTreinarRedeNeural 
      Caption         =   "Treinar"
      Height          =   300
      Left            =   5160
      TabIndex        =   0
      Top             =   1080
      Width           =   1600
   End
   Begin VB.Label lblTempoExecucao 
      Caption         =   "Tempo Execucao:"
      Height          =   375
      Left            =   5040
      TabIndex        =   29
      Top             =   2880
      Width           =   1605
   End
   Begin VB.Label lblTempoTreinamento 
      Caption         =   "Tempo Treinamento:"
      Height          =   255
      Left            =   5040
      TabIndex        =   28
      Top             =   2280
      Width           =   1605
   End
   Begin VB.Label lblEnderecoNomeArquivo 
      Caption         =   "Endereco e Nome do Arquivo:"
      Height          =   255
      Left            =   120
      TabIndex        =   27
      Top             =   120
      Width           =   4845
   End
   Begin VB.Label lblTipoDeltaS 
      Caption         =   "Tipo Delta S:"
      Height          =   255
      Left            =   120
      TabIndex        =   17
      Top             =   7080
      Width           =   1605
   End
   Begin VB.Label lblTipoErro 
      Caption         =   "Tipo Erro:"
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   6480
      Width           =   1605
   End
   Begin VB.Label lblTipoSaida 
      Caption         =   "Tipo Saida:"
      Height          =   255
      Left            =   120
      TabIndex        =   15
      Top             =   5880
      Width           =   1605
   End
   Begin VB.Label lblEpocaDisplay 
      Caption         =   "Epoca Display:"
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   5280
      Width           =   1605
   End
   Begin VB.Label lblWmax 
      Caption         =   "Wmax:"
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   4680
      Width           =   1605
   End
   Begin VB.Label lblAlpha 
      Caption         =   "Alpha:"
      Height          =   255
      Left            =   120
      TabIndex        =   10
      Top             =   4080
      Width           =   1605
   End
   Begin VB.Label lblEta 
      Caption         =   "Eta:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   3480
      Width           =   1605
   End
   Begin VB.Label lblErroLimite 
      Caption         =   "Erro Limite:"
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   2880
      Width           =   1605
   End
   Begin VB.Label lblErro 
      Caption         =   "Erro:"
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   2280
      Width           =   1605
   End
   Begin VB.Label lblIterecoes 
      Caption         =   "Iteracoes:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1680
      Width           =   1605
   End
   Begin VB.Label lblNumeroNeuronios 
      Caption         =   "Numero de Neuronios:"
      Height          =   255
      Left            =   120
      TabIndex        =   4
      Top             =   1080
      Width           =   1605
   End
End
Attribute VB_Name = "frmRedeNeural_VB6"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnAjustarParametros_Click()
    Endereco_Arquivo = txtEnderecoNomeArquivo.Text
    
    Call mtdAjustarParametrosRedeNeural(txtNumeroNeuronios.Text, txtIterecoes.Text, txtErroLimite.Text, txtEta.Text, txtAlpha.Text, txtWmax.Text, txtEpocaDisplay.Text, txtTipoSaida.Text, txtTipoErro.Text, txtTipoDeltaS.Text)
End Sub

Private Sub btnObterParametros_Click()
    Endereco_Arquivo = txtEnderecoNomeArquivo.Text
    
    Call mtdObterParametrosRedeNeural
End Sub

Private Sub btnTreinarRedeNeural_Click()
    Endereco_Arquivo = txtEnderecoNomeArquivo.Text
    
    txtTempoTreinamento.Text = mtdTreinamentoRedeNeural
End Sub

Private Sub btnExecutarRedeNeural_Click()
    Endereco_Arquivo = txtEnderecoNomeArquivo.Text
    
    txtTempoExecucao.Text = mtdExecucaoRedeNeural
End Sub

Private Sub Form_Load()
    Endereco_Arquivo = App.Path & "\Rede_Neural_VBA.xlsm"
    Planilha = "Parametros"
    
    txtEnderecoNomeArquivo.Text = Endereco_Arquivo
    
    Call mtdObterParametrosRedeNeural
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set xlwbook = Nothing
    Set xl = Nothing
End Sub

Public Sub mtdAjustarParametrosRedeNeural(Neuronios As Integer, Iteracoes As Long, ErroMaximo As Double, eta As Double, alpha As Double, wmax As Double, modEpocaDisplay As Double, TipoSaida As Double, TipoErro As Double, Tipo_Delta_S As Double)
    Set xlwbook = xl.Workbooks.Open(Endereco_Arquivo)
    
    xlwbook.Sheets(Planilha).Cells(1, 2).Value = Neuronios
    xlwbook.Sheets(Planilha).Cells(2, 2).Value = Iteracoes
    xlwbook.Sheets(Planilha).Cells(4, 2).Value = ErroMaximo
    
    xlwbook.Sheets(Planilha).Cells(6, 2).Value = eta
    xlwbook.Sheets(Planilha).Cells(7, 2).Value = alpha
    xlwbook.Sheets(Planilha).Cells(8, 2).Value = wmax
    
    xlwbook.Sheets(Planilha).Cells(10, 2).Value = modEpocaDisplay
    
    xlwbook.Sheets(Planilha).Cells(12, 2).Value = TipoSaida
    xlwbook.Sheets(Planilha).Cells(13, 2).Value = TipoErro
    xlwbook.Sheets(Planilha).Cells(14, 2).Value = Tipo_Delta_S
    
    xlwbook.Save
   
    'don't forget to do this or you'll not be able to open
    'book1.xls again, untill you restart you pc.
    xl.ActiveWorkbook.Close False, Endereco_Arquivo
    xl.Quit
End Sub

Public Sub mtdObterParametrosRedeNeural()
On Error GoTo Erro
    Set xlwbook = xl.Workbooks.Open(Endereco_Arquivo)
        
    txtNumeroNeuronios.Text = xlwbook.Sheets(Planilha).Cells(1, 2).Value
    txtIterecoes.Text = xlwbook.Sheets(Planilha).Cells(2, 2).Value
    txtErro.Text = xlwbook.Sheets(Planilha).Cells(3, 2).Value
    txtErroLimite.Text = xlwbook.Sheets(Planilha).Cells(4, 2).Value
    txtEta.Text = xlwbook.Sheets(Planilha).Cells(6, 2).Value
    txtAlpha.Text = xlwbook.Sheets(Planilha).Cells(7, 2).Value
    txtWmax.Text = xlwbook.Sheets(Planilha).Cells(8, 2).Value
    txtEpocaDisplay.Text = xlwbook.Sheets(Planilha).Cells(10, 2).Value
    txtTipoSaida.Text = xlwbook.Sheets(Planilha).Cells(12, 2).Value
    txtTipoErro.Text = xlwbook.Sheets(Planilha).Cells(13, 2).Value
    txtTipoDeltaS.Text = xlwbook.Sheets(Planilha).Cells(14, 2).Value
    
    'don't forget to do this or you'll not be able to open
    'book1.xls again, untill you restart you pc.
    xl.ActiveWorkbook.Close False, Endereco_Arquivo
    xl.Quit
Erro:
    MsgBox "O arquivo Excel não foi encontrado no endereco especificado.", vbOKOnly, "Aviso!"
End Sub
