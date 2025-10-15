Imports BasBE100
Imports ErpBS100
Imports IVndBS100
Imports Primavera.Extensibility.BusinessEntities.ExtensibilityService.EventArgs
Imports Primavera.Extensibility.Sales.Editors
Imports StdBE100
Imports StdPlatBS100
Imports VndBS100


' ==========================================
' CLASSE 1: UiEditorVendas
' ==========================================
Public Class UiEditorVendas
    Inherits EditorVendas

    Private transporteHelper As TransporteHelper
    Private descontosAplicados As Dictionary(Of String, Double)

    Public Overrides Sub ArtigoIdentificado(Artigo As String, NumLinha As Integer, ByRef Cancel As Boolean, e As ExtensibilityEventArgs)
        MyBase.ArtigoIdentificado(Artigo, NumLinha, Cancel, e)

        If DocumentoVenda.Tipodoc <> "GC" AndAlso DocumentoVenda.Tipodoc <> "GT" Then Exit Sub

        Dim idx As Integer = NumLinha - 1

        Try
            Dim dovnd As StdBELista = BSO.Consulta($"SELECT Armazem, StkActual FROM V_INV_ArtigoArmazem WHERE Armazem IN ('SEGF1','SEGF2') AND Artigo = '{Artigo}'")

            If dovnd IsNot Nothing AndAlso Not dovnd.Vazia Then
                While Not dovnd.NoFim
                    If Convert.ToDouble(dovnd.Valor("StkActual")) > 0 Then
                        If PSO.MensagensDialogos.MostraMensagemEx3(StdPlatBS100.StdBSTipos.TipoMsg.PRI_SimNao,
                            $"Artigo {Artigo} tem stock no armazém {dovnd.Valor("Armazem")}. Deseja usar este armazém?",
                            StdPlatBS100.StdBSTipos.IconId.PRI_Questiona, "", "") = StdPlatBS100.StdBSTipos.ResultMsg.PRI_Sim Then

                            Dim armz As String = dovnd.Valor("Armazem").ToString()
                            DocumentoVenda.Linhas(idx).Armazem = armz
                            DocumentoVenda.Linhas(idx).Localizacao = armz
                            DocumentoVenda.Linhas(idx).Descricao &= " | Material de segunda escolha"
                            Exit While
                        End If
                    End If
                    dovnd.Seguinte()
                End While
            End If
        Catch : End Try

        Try
            Dim lista As StdBELista = BSO.Consulta($"SELECT CDU_AntiAcido, CDU_Area FROM Artigo WHERE Artigo = '{Artigo}'")

            If lista IsNot Nothing AndAlso Not lista.Vazia Then
                Dim antiAcido As Boolean = If(IsDBNull(lista.Valor("CDU_AntiAcido")), False, Convert.ToBoolean(lista.Valor("CDU_AntiAcido")))

                If antiAcido Then
                    If PSO.MensagensDialogos.MostraMensagemEx3(StdPlatBS100.StdBSTipos.TipoMsg.PRI_SimNao,
                        $"O artigo {Artigo} está marcado como AntiÁcido. Deseja aplicar o tratamento?",
                        StdPlatBS100.StdBSTipos.IconId.PRI_Questiona, "", "") = StdPlatBS100.StdBSTipos.ResultMsg.PRI_Sim Then

                        Dim area As Decimal = If(IsDBNull(lista.Valor("CDU_Area")), 0D, Convert.ToDecimal(lista.Valor("CDU_Area")))
                        DocumentoVenda.Linhas(idx).PrecUnit += area * 0.4D
                        DocumentoVenda.Linhas(idx).Descricao &= " | Tratamento Antiácido"
                    End If
                End If
            End If
        Catch : End Try
    End Sub

    Public Overrides Sub TeclaPressionada(KeyCode As Integer, Shift As Integer, e As ExtensibilityEventArgs)
        MyBase.TeclaPressionada(KeyCode, Shift, e)

        If KeyCode = 83 AndAlso Shift = 4 AndAlso DocumentoVenda.Tipodoc = "ORC" Then
            Try

                transporteHelper = New TransporteHelper(BSO)

                Using frm As New FrmCodigoPostalZona()
                    frm.DocVenda = DocumentoVenda
                    frm.EditorHelper = transporteHelper

                    If frm.ShowDialog() <> DialogResult.OK Then Return

                    Dim distancia As Integer = frm.DistanciaFinal
                    Dim codigoPostal As String = frm.CodigoPostalSelecionado
                    Dim tipoTransporte As String = frm.TipoTransporteSelecionado
                    descontosAplicados = frm.DescontosAplicados

                    If distancia = 0 Then
                        MessageBox.Show("Não foi possível calcular a distância.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Return
                    End If

                    Dim precoTransporte As Double = transporteHelper.ObterPrecoTransporte(codigoPostal, distancia, tipoTransporte)

                    If precoTransporte = 0 Then
                        MessageBox.Show("Não foi possível calcular o preço de transporte.", "Aviso", MessageBoxButtons.OK, MessageBoxIcon.Warning)
                        Return
                    End If

                    AplicarDescontosETransporte(precoTransporte, frm.descontopp.Checked)

                End Using
            Catch ex As Exception
                MessageBox.Show($"Erro: {ex.Message}", "Erro", MessageBoxButtons.OK, MessageBoxIcon.Error)
            End Try
        End If
    End Sub

    Private Sub AplicarDescontosETransporte(precoTransporte As Double, aplicarDescontoPP As Boolean)
        Dim artigos As New List(Of String)
        For i As Integer = 0 To DocumentoVenda.Linhas.NumItens - 1
            Dim linha = DocumentoVenda.Linhas(i)
            If Not String.IsNullOrEmpty(linha.Artigo) Then artigos.Add(linha.Artigo)
        Next

        Dim qtMaxCargas As Dictionary(Of String, Double) = transporteHelper.ObterQtMaxCargaMultiplos(artigos)

        For i As Integer = 0 To DocumentoVenda.Linhas.NumItens - 1
            Dim linha = DocumentoVenda.Linhas(i)
            If String.IsNullOrEmpty(linha.Artigo) Then Continue For

            Try
                Dim desconto As Double = 0
                If descontosAplicados IsNot Nothing AndAlso descontosAplicados.ContainsKey(linha.Artigo) Then
                    desconto = descontosAplicados(linha.Artigo)
                End If

                Dim precoComDesconto As Double = linha.PrecUnit * (1 - desconto / 100)
                Dim qtMaxCarga As Double = If(qtMaxCargas.ContainsKey(linha.Artigo), qtMaxCargas(linha.Artigo), 0)

                If qtMaxCarga > 0 Then
                    Dim custoTransportePorUnidade As Double = precoTransporte / qtMaxCarga
                    linha.PrecUnit = precoComDesconto + custoTransportePorUnidade
                Else
                    linha.PrecUnit = precoComDesconto
                End If

            Catch ex As Exception
                MsgBox("Erro ao processar linha: " & ex.Message)
            End Try
        Next

        If aplicarDescontoPP Then
            Try
                Dim tipoLinhaDesconto As BasBE100.BasBETiposGcp.vdTipoLinhaEspecial =
                    CType(2, BasBE100.BasBETiposGcp.vdTipoLinhaEspecial)

                BSO.Vendas.Documentos.AdicionaLinhaEspecial(
                    DocumentoVenda,
                    tipoLinhaDesconto,
                    -23,
                    "Desconto valor s/mercadoria"
                )

            Catch ex As Exception
                MsgBox("Erro ao inserir desconto pronto pagamento: " & ex.Message)
            End Try
        End If
    End Sub

End Class

Public Class TransporteHelper
    Private _BSO As ErpBS100.ErpBS

    Public Sub New(bso As ErpBS100.ErpBS)
        Me._BSO = bso
    End Sub

    Public ReadOnly Property BSO As ErpBS100.ErpBS
        Get
            Return _BSO
        End Get
    End Property

    Public Function CalcularDistanciaAPI(origem As String, destino As String) As Integer
        Try
            Dim apiKey As String = "AIzaSyDd1r-93o0vpLh2gbkAq9hyKlWNtpyqOcA"
            Dim url As String = $"https://maps.googleapis.com/maps/api/distancematrix/json?origins={origem},Portugal&destinations={destino},Portugal&key={apiKey}"

            Using client As New System.Net.WebClient()
                client.Encoding = System.Text.Encoding.UTF8
                Dim resposta As String = client.DownloadString(url)
                Dim pattern As String = """value""\s*:\s*(\d+)"
                Dim match = System.Text.RegularExpressions.Regex.Match(resposta, pattern)
                If match.Success Then
                    Return Math.Round(Convert.ToInt32(match.Groups(1).Value) / 1000)
                End If
            End Using
        Catch
        End Try
        Return 0
    End Function

    Public Function ObterPrecoTransporte(codigoPostal As String, distancia As Integer, tipoTransporte As String) As Double
        Try
            Dim sql As String = $"SELECT CDU_precoEspecial FROM TDU_LocalidadesEspeciais WHERE CDU_codigopostal = '{codigoPostal}'"
            Dim res As StdBELista = _BSO.Consulta(sql)
            If res IsNot Nothing AndAlso Not res.Vazia Then
                Return Convert.ToDouble(res.Valor("CDU_precoEspecial"))
            End If

            Dim tabela As String = "TDU_tabelatransportesACL"
            sql = $"SELECT TOP 1 CDU_preco FROM {tabela} WHERE CDU_distancia >= {distancia} ORDER BY CDU_distancia ASC"
            res = _BSO.Consulta(sql)

            If res IsNot Nothing AndAlso Not res.Vazia Then
                Return Convert.ToDouble(res.Valor("CDU_preco"))
            End If
        Catch ex As Exception
            System.Diagnostics.Debug.WriteLine($"Erro ObterPrecoTransporte: {ex.Message}")
        End Try

        Return 0
    End Function

    Public Function ObterQtMaxCargaMultiplos(artigos As List(Of String)) As Dictionary(Of String, Double)
        Dim resultado As New Dictionary(Of String, Double)

        If artigos Is Nothing OrElse artigos.Count = 0 Then Return resultado

        Try
            Dim sql As String = $"SELECT Artigo, CDU_QtMaxCarga FROM Artigo WHERE Artigo IN ({String.Join(",", artigos.Select(Function(a) $"'{a}'"))})"
            Dim res As StdBELista = _BSO.Consulta(sql)

            If res IsNot Nothing AndAlso Not res.Vazia Then
                While Not res.NoFim
                    Dim artigo As String = res.Valor("Artigo").ToString()
                    Dim qtMaxCarga As Double = If(IsDBNull(res.Valor("CDU_QtMaxCarga")), 0, Convert.ToDouble(res.Valor("CDU_QtMaxCarga")))
                    resultado(artigo) = qtMaxCarga
                    res.Seguinte()
                End While
            End If
        Catch
        End Try

        Return resultado
    End Function
End Class
