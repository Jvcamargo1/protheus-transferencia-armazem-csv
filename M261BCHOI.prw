#Include "totvs.ch"

/* ==========================================================================
   IMPORTACAO DE TRANSFERENCIA POR CSV - MATA261 (Transferencia Multipla)
   Autor   : Joao Vitor Camargo (licenca MIT)
   Modulo  : SIGAEST (Estoque/Custos)

   O QUE FAZ
     Adiciona os botoes "Importar CSV" e "Baixar modelo CSV" (menu Outras Acoes) na tela INCLUIR da
     Transferencia Mod. II. O usuario escolhe um CSV, a rotina valida TODAS as
     linhas (tudo ou nada) e, estando tudo certo, preenche a grade da MATA261.
     O usuario confere e clica em Salvar (gravacao padrao da rotina, com o
     MA261LIN validando de novo antes de gravar).
     Havendo qualquer erro, a grade NAO e' alterada e um CSV com todos os erros
     e' entregue ao usuario (no PC dele, ao lado do CSV de origem; no WebApp
     sem Web-Agent, por download do navegador). Nada fica guardado no servidor.

   PONTO DE ENTRADA
     M261BCHOI - monta o array de botoes das telas de inclusao, visualizacao e
     estorno da MATA261. O botao so' e' criado na INCLUSAO.

   DEPENDENCIAS
     Nenhuma obrigatoria. Se a grade tiver o campo customizado D3_XJUST
     (justificativa), a 10a coluna do CSV e' gravada nele.
     MV_ULMES, MV_DBLQMOV - datas de fechamento / bloqueio de movimento.

   PARAMETRO (opcional)
     MV_XMAXCSV - Numerico. Maximo de linhas de dados por CSV. Padrao 200.

   LAYOUT DO CSV (separador ";", decimal com virgula, ANSI/Windows-1252)
     Primeira linha = cabecalho (obrigatorio). Colunas, na ordem da grade:
       1 Prod.Orig        obrigatoria
       2 Armazem Orig     obrigatoria
       3 Endereco Orig    se o produto controla localizacao
       4 Prod.Destino     vazio = igual ao de origem
       5 Armazem Destino  obrigatoria
       6 Endereco Destino se o produto controla localizacao
       7 Lote             se o produto controla rastro
       8 Quantidade       obrigatoria
       9 Lote Destino     vazio = igual ao lote de origem
      10 Justif.          opcional (a coluna toda pode ser omitida); exige D3_XJUST
     Tolerancias para o Excel: armazem sem zero a esquerda ("1" vira "01"),
     produto numerico sem zeros a esquerda (ver TAM_CODNUM) e lote
     numerico sem zeros a esquerda (aceita se houver um unico lote equivalente).

   VALIDACOES (tudo ou nada)
     formato/colunas, quantidade (> 0 e casas decimais), produto, armazens
     (NNR), controle de lote/endereco, endereco cadastrado (SBE), saldo
     disponivel (lote SB8 / endereco SBF / saldo SB2) SOMANDO as linhas
     repetidas do proprio CSV, data de movimento (MV_ULMES / MV_DBLQMOV),
     origem igual ao destino e linhas duplicadas.
     Produto bloqueado (B1_MSBLQL) NAO e' verificado por esta rotina.
     Regras proprias da empresa podem ser incluidas em ValidaCsv().

   NOTAS DE IMPLEMENTACAO
     - O WebApp so' abre a janela de selecao de arquivo se ela sair direto do
       clique do usuario; por isso a rotina nao exibe nenhuma tela antes dela
       (as conferencias iniciais sao silenciosas).
     - aCols e' alterado SEMPRE no proprio array (nunca reatribuido), para nao
       perder a referencia do objeto da grade.
     - SQL (sintaxe SQL Server): sempre D_E_L_E_T_ = ' ' e filtro de filial
       por xFilial(), parametros por FWExecStatement.

   HISTORICO
     11/12/2026  Versao inicial.
     11/12/2026  Botao "Baixar modelo CSV" (U_ModTr261); entrega de arquivo unificada (EntregaArq).
     22/12/2026  Versao publica: filtro de filial nas consultas e justificativa opcional.
   ========================================================================== */

#Define CSV_SEP     ";"
#Define CSV_NCOLS   10      // colunas do layout
#Define CSV_NMIN    9       // minimo aceito (Justif. e' opcional)
// Tamanho dos codigos de produto numericos, para repor os zeros que o Excel
// remove (ex.: 9). Com 0, o produto precisa ser digitado exatamente.
#Define TAM_CODNUM  0

// ---- posicoes de cada linha lida do CSV (aLinhas[n][...])
#Define IC_NLIN     1
#Define IC_PRODO    2
#Define IC_LOCO     3
#Define IC_ENDO     4
#Define IC_PRODD    5
#Define IC_LOCD     6
#Define IC_ENDD     7
#Define IC_LOTE     8
#Define IC_QTDTXT   9
#Define IC_LOTED    10
#Define IC_JUST     11
#Define IC_QTD      12
#Define IC_CODO     13
#Define IC_CODD     14
#Define IC_DESCO    15
#Define IC_DESCD    16
#Define IC_UMO      17
#Define IC_UMD      18
#Define IC_LOTEOR   19
#Define IC_LOTEDR   20
#Define IC_ENDOR    21
#Define IC_ENDDR    22
#Define IC_DTVAL    23
#Define IC_DTVALD   24
#Define IC_QTD2     25
#Define IC_NCOL     25

// ---- posicoes das colunas na grade da MATA261 (aPos[...])
#Define GP_PRODO    1
#Define GP_LOCO     2
#Define GP_ENDO     3
#Define GP_PRODD    4
#Define GP_LOCD     5
#Define GP_ENDD     6
#Define GP_LOTE     7
#Define GP_LOTED    8
#Define GP_QTD      9
#Define GP_JUST     10
#Define GP_UMO      11
#Define GP_UMD      12
#Define GP_DESCO    13
#Define GP_DESCD    14
#Define GP_QTD2     15
#Define GP_VAL      16
#Define GP_VALD     17
#Define GP_NCOL     17

// ---- posicoes do cadastro de produto lido (aProd[...])
#Define PR_COD      1
#Define PR_DESC     2
#Define PR_UM       3
#Define PR_SEGUM    4
#Define PR_CONV     5
#Define PR_RASTRO   6
#Define PR_LOCALIZ  7


/*/{Protheus.doc} M261BCHOI
    Ponto de entrada - monta o array de botoes das telas da MATA261
    (inclusao, visualizacao e estorno). O botao "Importar CSV" so' e' criado
    na INCLUSAO.
    @type  User Function
    @author Joao Vitor Camargo
    @since 11/12/2026
    @return aButtons, Array, {bitmap, bloco de codigo, titulo} de cada botao
/*/
User Function M261BCHOI()
Local aButtons := {}

// a rotina chama este PE em A261Visual, A261Inclui e A261Estorn
If IsInCallStack("A261INCLUI")
    aAdd(aButtons, {"NOTE", {|| U_ImpTr261()}, "Importar CSV"})
    aAdd(aButtons, {"DISCOS", {|| U_ModTr261()}, "Baixar modelo CSV"})
EndIf

Return aButtons


/*/{Protheus.doc} ImpTr261
    Rotina do botao "Importar CSV": le o CSV, valida tudo (tudo ou nada) e
    preenche a grade da Transferencia Mod. II.
    @type  User Function
    @author Joao Vitor Camargo
    @since 11/12/2026
    @return Nil
/*/
User Function ImpTr261()
Local aPos     := {}
Local aLinhas  := {}
Local aErros   := {}
Local aCache   := {}
Local cMsgPos  := ""
Local cArqSrv  := ""
Local cPastaCl := ""
Local cNomeCsv := ""
Local cDirTmp  := ""
Local cResult  := ""
Local lSrvArq  := .F.
Local lFatal   := .F.
Local nMax     := 0
Local nCarga   := 0

// --- 1) conferencias silenciosas (sem tela)
If Type("aCols") <> "A" .Or. Type("aHeader") <> "A"
    MsgStop("Estrutura da grade da MATA261 nao reconhecida. Acione a TI.", "Importar CSV")
    Return Nil
EndIf

aPos := ResolvePos(@cMsgPos)
If Empty(aPos)
    MsgStop(cMsgPos, "Importar CSV")
    Return Nil
EndIf

If !GridVazia(aPos)
    MsgStop("A grade ja possui linhas digitadas. Exclua as linhas (ou feche e abra a inclusao " + ;
            "novamente) e clique em Importar CSV com a grade vazia.", "Importar CSV")
    Return Nil
EndIf

nMax := SuperGetMV("MV_XMAXCSV", .F., 200)
If ValType(nMax) == "C"
    nMax := Val(nMax)
EndIf
If nMax <= 0
    nMax := 200
EndIf

// --- 2) selecao do arquivo (primeira tela: precisa sair do clique do usuario)
If !PegaCsv(@cArqSrv, @cPastaCl, @cNomeCsv, @cDirTmp, @lSrvArq)
    LimpaTmp(cDirTmp, cArqSrv, lSrvArq)
    Return Nil
EndIf

// --- 3) leitura e validacao
lFatal := LeCsv(cArqSrv, nMax, @aLinhas, @aErros, aCache)
If !lFatal
    ValidaCsv(aLinhas, aErros, aPos, aCache)
EndIf

// --- 4) resultado
If !Empty(aErros)
    cResult := "REPROVADO (" + cValToChar(Len(aErros)) + " erro(s))"
    TrataErros(aErros, cNomeCsv, cPastaCl, lSrvArq, cDirTmp)
Else
    nCarga := PreencheGr(aLinhas, aPos)
    cResult := "APROVADO (" + cValToChar(nCarga) + " linha(s) carregadas na grade)"
    MsgInfo(cValToChar(nCarga) + " linha(s) carregadas na grade." + CRLF + CRLF + ;
            "Confira os dados e clique em Salvar para gravar a transferencia.", "Importar CSV")
EndIf

LogImp("usuario=" + RetCodUsr() + " (" + AllTrim(UsrRetName(RetCodUsr())) + ")" + ;
       " | arquivo=" + cNomeCsv + ".csv | resultado=" + cResult)

LimpaTmp(cDirTmp, cArqSrv, lSrvArq)

Return Nil


/*/{Protheus.doc} ModTr261
    Rotina do botao "Baixar modelo CSV": o usuario escolhe a pasta de destino
    no PC; a planilha modelo (cabecalho + 2 linhas de exemplo) e' gerada numa
    pasta temporaria do servidor e copiada para la (CpyS2T). Se a copia para a
    pasta escolhida nao for possivel, tenta o download pelo navegador (CpyS2TW)
    e, por ultimo, a pasta temporaria do PC. Nada fica no servidor.
    As linhas de exemplo usam o produto 000000000 (inexistente) de proposito:
    se o modelo for importado sem editar, a rotina rejeita as linhas.
    @type  User Function
    @author Joao Vitor Camargo
    @since 11/12/2026
    @return Nil
/*/
User Function ModTr261()
Local oWriter  := Nil
Local cDirTmp  := ""
Local cArqSrv  := ""
Local cNomeArq := "MODELO_TRANSFERENCIA_MOD2.csv"
Local cDest    := ""
Local cMsg     := ""
Local cPasta   := ""

// primeira tela: o seletor de pasta precisa sair direto do clique do usuario
cPasta := cGetFile("Pasta|*.*", "Escolha a pasta onde salvar o modelo", 0, "", .F., ;
                   GETF_LOCALHARD + GETF_NETWORKDRIVE + GETF_RETDIRECTORY, .F.)
If Empty(cPasta)
    Return Nil
EndIf
If !(Right(cPasta, 1) $ "\/")
    cPasta += "\"
EndIf

cDirTmp := CriaTmp()
If Empty(cDirTmp)
    MsgStop("Nao foi possivel criar a pasta temporaria no servidor. Acione a TI.", "Baixar modelo CSV")
    Return Nil
EndIf

cArqSrv := cDirTmp + "\" + cNomeArq
oWriter := FWFileWriter():New(cArqSrv, .T.)
If !oWriter:Create()
    DirRemove(cDirTmp)
    MsgStop("Nao foi possivel gerar o arquivo modelo. Acione a TI.", "Baixar modelo CSV")
    Return Nil
EndIf

oWriter:Write("Prod.Orig;Armazem Orig;Endereco Orig;Prod.Destino;Armazem Destino;Endereco Destino;" + ;
              "Lote;Quantidade;Lote Destino;Justif." + CRLF)
oWriter:Write("000000000;01;A01;;02;B01;LOTE123;10,5;;" + CRLF)
oWriter:Write("000000000;01;;;03;;;25;;" + CRLF)
oWriter:Close()

cDest := EntregaArq(cArqSrv, cNomeArq, cPasta, .F.)

If File(cArqSrv)
    FErase(cArqSrv)
EndIf
DirRemove(cDirTmp)

If Empty(cDest)
    MsgStop("Nao foi possivel entregar o arquivo modelo. Acione a TI.", "Baixar modelo CSV")
Else
    cMsg := "Modelo salvo em: " + cDest + CRLF + CRLF + ;
            "Apague as 2 linhas de exemplo, preencha com os seus dados (separador ';', decimal com virgula) " + ;
            "e mantenha a primeira linha (cabecalho). Salve como CSV (separado por virgulas), formato ANSI."
    MsgInfo(cMsg, "Baixar modelo CSV")
EndIf

Return Nil


/*/{Protheus.doc} GridVazia
    (Static) .T. se a grade da MATA261 nao tem nenhuma linha preenchida
    (linhas deletadas sao ignoradas).
/*/
Static Function GridVazia(aPos)
Local lVazia := .T.
Local nI     := 0
Local nUlt   := 0

For nI := 1 To Len(aCols)
    nUlt := Len(aCols[nI])
    If ValType(aCols[nI][nUlt]) == "L" .And. aCols[nI][nUlt]
        Loop
    EndIf
    If !Empty(aCols[nI][aPos[GP_PRODO]]) .Or. !Empty(aCols[nI][aPos[GP_PRODD]]) .Or. ;
       !Empty(aCols[nI][aPos[GP_QTD]])
        lVazia := .F.
        Exit
    EndIf
Next nI

Return lVazia


/*/{Protheus.doc} ResolvePos
    (Static) Localiza, no aHeader da grade, a posicao de cada coluna usada.
    D3_COD, D3_LOCAL e demais campos aparecem DUAS vezes na MATA261 (1a =
    origem, 2a = destino). Para as colunas duplicadas usa o titulo como
    alternativa. Devolve {} (e a mensagem em cMsg) se faltar coluna obrigatoria.
/*/
Static Function ResolvePos(cMsg)
Local aPos := Array(GP_NCOL)

aFill(aPos, 0)

aPos[GP_PRODO] := PosCampo(aHeader, "D3_COD",     1)
aPos[GP_LOCO]  := PosCampo(aHeader, "D3_LOCAL",   1)
aPos[GP_ENDO]  := PosCampo(aHeader, "D3_LOCALIZ", 1)
aPos[GP_PRODD] := PosCampo(aHeader, "D3_COD",     2)
aPos[GP_LOCD]  := PosCampo(aHeader, "D3_LOCAL",   2)
aPos[GP_ENDD]  := PosCampo(aHeader, "D3_LOCALIZ", 2)
aPos[GP_LOTE]  := PosCampo(aHeader, "D3_LOTECTL", 1)
aPos[GP_LOTED] := PosCampo(aHeader, "D3_LOTECTL", 2)
aPos[GP_QTD]   := PosCampo(aHeader, "D3_QUANT",   1)
aPos[GP_JUST]  := PosCampo(aHeader, "D3_XJUST",   1)
aPos[GP_UMO]   := PosCampo(aHeader, "D3_UM",      1)
aPos[GP_UMD]   := PosCampo(aHeader, "D3_UM",      2)
aPos[GP_QTD2]  := PosCampo(aHeader, "D3_QTSEGUM", 1)
aPos[GP_VAL]   := PosCampo(aHeader, "D3_DTVALID", 1)
aPos[GP_VALD]  := PosCampo(aHeader, "D3_DTVALID", 2)
aPos[GP_DESCO] := PosTitulo(aHeader, "DESCORIG")
aPos[GP_DESCD] := PosTitulo(aHeader, "DESCDESTINO")

If aPos[GP_ENDO] == 0
    aPos[GP_ENDO] := PosTitulo(aHeader, "ENDERECOORIG")
EndIf
If aPos[GP_ENDD] == 0
    aPos[GP_ENDD] := PosTitulo(aHeader, "ENDERECODESTINO")
EndIf
If aPos[GP_LOTED] == 0
    aPos[GP_LOTED] := PosTitulo(aHeader, "LOTEDESTINO")
EndIf
If aPos[GP_VALD] == 0
    aPos[GP_VALD] := PosTitulo(aHeader, "VALIDADEDESTINO")
EndIf

If aPos[GP_PRODO] == 0 .Or. aPos[GP_LOCO] == 0 .Or. aPos[GP_ENDO] == 0 .Or. ;
   aPos[GP_PRODD] == 0 .Or. aPos[GP_LOCD] == 0 .Or. aPos[GP_ENDD] == 0 .Or. ;
   aPos[GP_LOTE] == 0 .Or. aPos[GP_LOTED] == 0 .Or. aPos[GP_QTD] == 0
    cMsg := "Estrutura da grade da MATA261 nao reconhecida (coluna obrigatoria ausente no aHeader). " + ;
            "Acione a TI."
    Return {}
EndIf

Return aPos


/*/{Protheus.doc} PosCampo
    (Static) Posicao no aHeader da N-esima ocorrencia de um campo.
    @return nPos, Numerico (0 = nao encontrado)
/*/
Static Function PosCampo(aHead, cCampo, nOcorr)
Local nPos   := 0
Local nAchou := 0
Local nX     := 0

For nX := 1 To Len(aHead)
    If AllTrim(aHead[nX][2]) == cCampo
        nAchou++
        If nAchou == nOcorr
            nPos := nX
            Exit
        EndIf
    EndIf
Next nX

Return nPos


/*/{Protheus.doc} PosTitulo
    (Static) Posicao no aHeader da coluna cujo titulo normalizado
    (maiusculo, sem pontos e sem espacos) e' igual a cChave.
/*/
Static Function PosTitulo(aHead, cChave)
Local nPos := 0
Local nX   := 0

For nX := 1 To Len(aHead)
    If NormTit(aHead[nX][1]) == cChave
        nPos := nX
        Exit
    EndIf
Next nX

Return nPos


Static Function NormTit(cTit)
Local cRet := Upper(AllTrim(cTit))

cRet := StrTran(cRet, ".", "")
cRet := StrTran(cRet, " ", "")

Return cRet


/*/{Protheus.doc} CriaTmp
    (Static) Cria uma pasta temporaria unica no servidor (a partir do
    rootpath). Devolve "" se nao conseguir. A pasta e seu conteudo sao
    removidos ao final da importacao.
/*/
Static Function CriaTmp()
Local cBase := "\temp\"
Local cDir  := ""
Local cUniq := ""

cUniq := RetCodUsr() + "_" + DtoS(Date()) + "_" + StrTran(Time(), ":", "") + "_" + cValToChar(ThreadId())

If !ExistDir(cBase)
    MakeDir(cBase)
EndIf
If !ExistDir(cBase)
    cBase := "\system\"
EndIf

cDir := cBase + "trf261_" + cUniq
MakeDir(cDir)
If !ExistDir(cDir)
    cDir := ""
EndIf

Return cDir


/*/{Protheus.doc} PegaCsv
    (Static) Abre a janela de selecao do CSV e deixa o arquivo legivel no
    servidor.
      - SmartClient Desktop / WebApp com Web-Agent: o caminho devolvido e' do
        PC do usuario -> copia para uma pasta temporaria do servidor (CpyT2S).
      - WebApp sem Web-Agent: o proprio WebApp ja enviou o arquivo ao servidor
        e devolve o caminho la -> le direto de la.
    @return lOk, Logico
/*/
Static Function PegaCsv(cArqSrv, cPastaCl, cNomeCsv, cDirTmp, lSrvArq)
Local cArq   := ""
Local cDrive := ""
Local cDir   := ""
Local cNome  := ""
Local cExt   := ""
Local lOk    := .F.
Local lCopia := .F.
Local bErro  := Nil

cArq := cGetFile("Arquivos CSV (*.csv)|*.csv", "Selecione o CSV de transferencia", 1, "", .F., ;
                 GETF_LOCALHARD + GETF_NETWORKDRIVE, .F.)
If Empty(cArq)
    Return .F.
EndIf

SplitPath(cArq, @cDrive, @cDir, @cNome, @cExt)
If Upper(cExt) <> ".CSV"
    MsgStop("Selecione um arquivo com extensao .csv.", "Importar CSV")
    Return .F.
EndIf

cNomeCsv := cNome
cPastaCl := cDrive + cDir

cDirTmp := CriaTmp()
If Empty(cDirTmp)
    MsgStop("Nao foi possivel criar a pasta temporaria no servidor. Acione a TI.", "Importar CSV")
    Return .F.
EndIf

// a) arquivo no PC do usuario (Desktop ou Web-Agent)
bErro := ErrorBlock({|e| Break(e)})
Begin Sequence
    lCopia := CpyT2S(cArq, cDirTmp, .F., .F.)
Recover
    lCopia := .F.
End Sequence
ErrorBlock(bErro)

If lCopia
    cArqSrv := cDirTmp + "\" + cNome + cExt
    lSrvArq := .F.
    lOk     := File(cArqSrv)
ElseIf File(cArq)
    // b) WebApp sem Web-Agent: o caminho devolvido ja e' do servidor
    cArqSrv  := cArq
    lSrvArq  := .T.
    cPastaCl := ""
    lOk      := .T.
EndIf

If !lOk
    MsgStop("Nao foi possivel acessar o arquivo selecionado:" + CRLF + cArq + CRLF + CRLF + ;
            "Acione a TI.", "Importar CSV")
EndIf

Return lOk


/*/{Protheus.doc} LimpaTmp
    (Static) Remove o arquivo copiado e a pasta temporaria do servidor.
    O arquivo enviado pelo WebApp (lSrvArq) e' gerenciado pelo proprio WebApp
    e nao e' apagado aqui.
/*/
Static Function LimpaTmp(cDirTmp, cArqSrv, lSrvArq)

If !Empty(cDirTmp)
    If !lSrvArq .And. !Empty(cArqSrv)
        If File(cArqSrv)
            FErase(cArqSrv)
        EndIf
    EndIf
    DirRemove(cDirTmp)
EndIf

Return Nil


/*/{Protheus.doc} LeCsv
    (Static) Le o CSV do servidor e monta aLinhas (uma entrada por linha de
    dados). Erros de formato vao para aErros. A primeira linha nao vazia e' o
    cabecalho. Devolve .T. se o erro for FATAL (nao adianta validar).
/*/
Static Function LeCsv(cArqSrv, nMax, aLinhas, aErros, aCache)
Local oFile    := Nil
Local cLinha   := ""
Local aCampos  := {}
Local aReg     := {}
Local aProd    := {}
Local nLin     := 0
Local nI       := 0
Local nDados   := 0
Local lFatal   := .F.
Local lCab     := .F.
Local lVazia   := .T.
Local lExtra   := .F.
Local cBom     := Chr(239) + Chr(187) + Chr(191)

oFile := FWFileReader():New(cArqSrv)
If !oFile:Open()
    AddErro(aErros, Nil, "Nao foi possivel abrir o arquivo CSV no servidor.")
    Return .T.
EndIf

While oFile:HasLine()
    cLinha := oFile:GetLine()
    nLin++

    If nLin == 1 .And. Left(cLinha, 3) == cBom
        AddErro(aErros, Nil, "O arquivo esta em UTF-8 (com BOM). Salve-o como 'CSV (separado por virgulas)' " + ;
                             "(ANSI/Windows-1252) e tente novamente.")
        lFatal := .T.
        Exit
    EndIf

    cLinha  := StrTran(StrTran(cLinha, Chr(13), ""), Chr(10), "")
    aCampos := CsvSplit(cLinha)

    // linha vazia (so separadores) e' ignorada
    lVazia := .T.
    For nI := 1 To Len(aCampos)
        If !Empty(AllTrim(aCampos[nI]))
            lVazia := .F.
            Exit
        EndIf
    Next nI
    If lVazia
        Loop
    EndIf

    // primeira linha = cabecalho
    If !lCab
        lCab := .T.
        If Len(aCampos) < CSV_NMIN
            AddErro(aErros, Nil, "Cabecalho com " + cValToChar(Len(aCampos)) + " coluna(s); o layout tem " + ;
                                 cValToChar(CSV_NMIN) + " ou " + cValToChar(CSV_NCOLS) + " colunas.")
            lFatal := .T.
            Exit
        EndIf
        aProd := BuscaProd(aCampos[1], aCache)
        If !Empty(aProd)
            AddErro(aErros, Nil, "A primeira linha do arquivo deve ser o cabecalho (ela parece ser um produto).")
            lFatal := .T.
            Exit
        EndIf
        Loop
    EndIf

    // linha de dados
    lExtra := .F.
    For nI := CSV_NCOLS + 1 To Len(aCampos)
        If !Empty(AllTrim(aCampos[nI]))
            lExtra := .T.
        EndIf
    Next nI

    aReg := Array(IC_NCOL)
    aFill(aReg, "")
    aReg[IC_NLIN] := nLin
    If Len(aCampos) >= CSV_NMIN
        aReg[IC_PRODO]  := AllTrim(aCampos[1])
        aReg[IC_LOCO]   := AllTrim(aCampos[2])
        aReg[IC_ENDO]   := AllTrim(aCampos[3])
        aReg[IC_PRODD]  := AllTrim(aCampos[4])
        aReg[IC_LOCD]   := AllTrim(aCampos[5])
        aReg[IC_ENDD]   := AllTrim(aCampos[6])
        aReg[IC_LOTE]   := AllTrim(aCampos[7])
        aReg[IC_QTDTXT] := AllTrim(aCampos[8])
        aReg[IC_LOTED]  := AllTrim(aCampos[9])
        If Len(aCampos) >= CSV_NCOLS
            aReg[IC_JUST] := AllTrim(aCampos[CSV_NCOLS])
        EndIf
    Else
        aReg[IC_PRODO] := AllTrim(aCampos[1])
    EndIf
    aReg[IC_QTD]    := 0
    aReg[IC_QTD2]   := 0
    nDados++

    If Len(aCampos) < CSV_NMIN
        AddErro(aErros, aReg, "Linha com " + cValToChar(Len(aCampos)) + " coluna(s); esperado pelo menos " + ;
                              cValToChar(CSV_NMIN) + ".")
    ElseIf lExtra
        AddErro(aErros, aReg, "Linha com colunas a mais (esperado " + cValToChar(CSV_NCOLS) + ").")
    Else
        aAdd(aLinhas, aReg)
    EndIf
EndDo

oFile:Close()

If !lFatal
    If nDados == 0
        AddErro(aErros, Nil, "O arquivo nao tem linhas de dados (apenas cabecalho ou vazio).")
        lFatal := .T.
    ElseIf nDados > nMax
        AddErro(aErros, Nil, "O arquivo tem " + cValToChar(nDados) + " linhas de dados; o limite por arquivo e' " + ;
                             cValToChar(nMax) + " (parametro MV_XMAXCSV). Divida o arquivo.")
        lFatal := .T.
    EndIf
EndIf

Return lFatal


/*/{Protheus.doc} CsvSplit
    (Static) Separa uma linha CSV por ";" respeitando campos entre aspas
    (aspas duplas dentro do campo vem duplicadas). Mantem campos vazios.
/*/
Static Function CsvSplit(cLinha)
Local aCampos := {}
Local cCampo  := ""
Local cAsp    := Chr(34)
Local cCh     := ""
Local lAspas  := .F.
Local nI      := 1
Local nTam    := Len(cLinha)

While nI <= nTam
    cCh := SubStr(cLinha, nI, 1)
    If lAspas
        If cCh == cAsp
            If nI < nTam .And. SubStr(cLinha, nI + 1, 1) == cAsp
                cCampo += cAsp
                nI++
            Else
                lAspas := .F.
            EndIf
        Else
            cCampo += cCh
        EndIf
    Else
        If cCh == cAsp
            lAspas := .T.
        ElseIf cCh == CSV_SEP
            aAdd(aCampos, cCampo)
            cCampo := ""
        Else
            cCampo += cCh
        EndIf
    EndIf
    nI++
EndDo

aAdd(aCampos, cCampo)

Return aCampos


/*/{Protheus.doc} AddErro
    (Static) Registra um erro. aLin = Nil para erro geral do arquivo (linha 0).
    Estrutura: {linha CSV, prod orig, arm orig, end orig, prod dest, arm dest,
                end dest, lote, quantidade, lote dest, justif, mensagem}
/*/
Static Function AddErro(aErros, aLin, cMsg)

If aLin == Nil
    aAdd(aErros, {0, "", "", "", "", "", "", "", "", "", "", cMsg})
Else
    aAdd(aErros, {aLin[IC_NLIN], aLin[IC_PRODO], aLin[IC_LOCO], aLin[IC_ENDO], aLin[IC_PRODD], ;
                  aLin[IC_LOCD], aLin[IC_ENDD], aLin[IC_LOTE], aLin[IC_QTDTXT], aLin[IC_LOTED], ;
                  aLin[IC_JUST], cMsg})
EndIf

Return Nil


/*/{Protheus.doc} ValidaCsv
    (Static) Valida todas as linhas (tudo ou nada) e resolve os valores reais
    do sistema (codigos, lotes e enderecos como gravados, descricoes, UM,
    validades). Erros vao para aErros.
/*/
Static Function ValidaCsv(aLinhas, aErros, aPos, aCache)
Local aLin     := {}
Local aProdO   := {}
Local aProdD   := {}
Local aLocais  := {}
Local aAcLot   := {}
Local aAcEnd   := {}
Local aAcB2    := {}
Local aVistas  := {}
Local aSL      := {}
Local aSE      := {}
Local aSB2     := {}
Local dUlMes   := CToD("")
Local dBlqMov  := CToD("")
Local nDec     := TamSX3("D3_QUANT")[2]
Local nTamJust := 0
Local nTamLote := TamSX3("D3_LOTECTL")[1]
Local nI       := 0
Local nErr0    := 0
Local nQtd     := 0
Local nAnt     := 0
Local nPosV    := 0
Local cLocO    := ""
Local cLocD    := ""
Local cCodO    := ""
Local cCodD    := ""
Local cLoteOR  := ""
Local cLoteDR  := ""
Local cEndOR   := ""
Local cEndDR   := ""
Local cChave   := ""
Local lLoteO   := .F.
Local lLoteD   := .F.
Local lEndO    := .F.
Local lEndD    := .F.

// --- parametros e dependencias lidos uma unica vez
dUlMes  := SuperGetMV("MV_ULMES", .F., CToD(""))
dBlqMov := SuperGetMV("MV_DBLQMOV", .F., CToD(""))

// tamanho da justificativa vem da propria grade (o campo e' opcional)
If aPos[GP_JUST] > 0
    nTamJust := aHeader[aPos[GP_JUST]][4]
EndIf

If ValType(dUlMes) == "D" .And. !Empty(dUlMes) .And. dDataBase <= dUlMes
    AddErro(aErros, Nil, "Data de movimento " + DtoC(dDataBase) + " nao posterior ao ultimo fechamento de estoque (" + ;
                         DtoC(dUlMes) + ").")
EndIf
If ValType(dBlqMov) == "D" .And. !Empty(dBlqMov) .And. dDataBase <= dBlqMov
    AddErro(aErros, Nil, "Data de movimento " + DtoC(dDataBase) + " bloqueada para movimentacao (MV_DBLQMOV = " + ;
                         DtoC(dBlqMov) + ").")
EndIf

aLocais := LoadLocais()

For nI := 1 To Len(aLinhas)
    aLin  := aLinhas[nI]
    nErr0 := Len(aErros)

    // ---- quantidade
    nQtd := 0
    If !ParseQtd(aLin[IC_QTDTXT], @nQtd) .Or. nQtd <= 0
        AddErro(aErros, aLin, "Quantidade invalida (informe um numero maior que zero, decimal com virgula).")
    ElseIf Round(nQtd, nDec) <> nQtd
        AddErro(aErros, aLin, "Quantidade com mais de " + cValToChar(nDec) + " casa(s) decimal(is).")
    EndIf
    aLin[IC_QTD] := nQtd

    // ---- armazens
    cLocO := NormLoc(aLin[IC_LOCO])
    cLocD := NormLoc(aLin[IC_LOCD])
    aLin[IC_LOCO] := cLocO
    aLin[IC_LOCD] := cLocD
    If Empty(cLocO) .Or. aScan(aLocais, {|x| x == cLocO}) == 0
        AddErro(aErros, aLin, "Armazem de origem invalido ou inexistente: [" + cLocO + "].")
    EndIf
    If Empty(cLocD) .Or. aScan(aLocais, {|x| x == cLocD}) == 0
        AddErro(aErros, aLin, "Armazem de destino invalido ou inexistente: [" + cLocD + "].")
    EndIf

    // ---- produtos
    aProdO := BuscaProd(aLin[IC_PRODO], aCache)
    If Empty(aProdO)
        AddErro(aErros, aLin, "Produto de origem nao encontrado: [" + aLin[IC_PRODO] + "]. " + ;
                              "Se o codigo comeca com zero, formate a coluna como Texto no Excel.")
    EndIf
    If Empty(aLin[IC_PRODD])
        aProdD := aProdO
    Else
        aProdD := BuscaProd(aLin[IC_PRODD], aCache)
        If Empty(aProdD)
            AddErro(aErros, aLin, "Produto de destino nao encontrado: [" + aLin[IC_PRODD] + "].")
        EndIf
    EndIf

    If Len(aErros) > nErr0
        Loop
    EndIf

    cCodO := AllTrim(aProdO[PR_COD])
    cCodD := AllTrim(aProdD[PR_COD])
    aLin[IC_CODO]  := cCodO
    aLin[IC_CODD]  := cCodD
    aLin[IC_DESCO] := aProdO[PR_DESC]
    aLin[IC_DESCD] := aProdD[PR_DESC]
    aLin[IC_UMO]   := aProdO[PR_UM]
    aLin[IC_UMD]   := aProdD[PR_UM]

    lLoteO := (aProdO[PR_RASTRO] $ "LS")
    lLoteD := (aProdD[PR_RASTRO] $ "LS")
    lEndO  := (aProdO[PR_LOCALIZ] == "S")
    lEndD  := (aProdD[PR_LOCALIZ] == "S")

    // ---- controle de lote / endereco / justificativa
    If lLoteO .And. Empty(aLin[IC_LOTE])
        AddErro(aErros, aLin, "Produto " + cCodO + " controla lote: informe o Lote.")
    EndIf
    If !lLoteO .And. !Empty(aLin[IC_LOTE])
        AddErro(aErros, aLin, "Produto " + cCodO + " nao controla lote: deixe o Lote em branco.")
    EndIf
    If lEndO .And. Empty(aLin[IC_ENDO])
        AddErro(aErros, aLin, "Produto " + cCodO + " controla localizacao: informe o Endereco de origem.")
    EndIf
    If !lEndO .And. !Empty(aLin[IC_ENDO])
        AddErro(aErros, aLin, "Produto " + cCodO + " nao controla localizacao: deixe o Endereco de origem em branco.")
    EndIf
    If lEndD .And. Empty(aLin[IC_ENDD])
        AddErro(aErros, aLin, "Produto " + cCodD + " controla localizacao: informe o Endereco de destino.")
    EndIf
    If !lEndD .And. !Empty(aLin[IC_ENDD])
        AddErro(aErros, aLin, "Produto " + cCodD + " nao controla localizacao: deixe o Endereco de destino em branco.")
    EndIf
    If !lLoteD .And. !Empty(aLin[IC_LOTED])
        AddErro(aErros, aLin, "Produto de destino " + cCodD + " nao controla lote: deixe o Lote Destino em branco.")
    EndIf
    If lLoteD .And. !lLoteO .And. Empty(aLin[IC_LOTED])
        AddErro(aErros, aLin, "Produto de destino " + cCodD + " controla lote e o de origem nao: informe o Lote Destino.")
    EndIf
    If !Empty(aLin[IC_JUST])
        If aPos[GP_JUST] == 0
            AddErro(aErros, aLin, "A grade nao tem a coluna Justif. (D3_XJUST): deixe a coluna Justif. em branco.")
        ElseIf nTamJust > 0 .And. Len(aLin[IC_JUST]) > nTamJust
            AddErro(aErros, aLin, "Justificativa com mais de " + cValToChar(nTamJust) + " caracteres.")
        EndIf
    EndIf

    If Len(aErros) > nErr0
        Loop
    EndIf

    // ---- linha duplicada (todas as colunas iguais)
    cChave := Upper(cCodO + "|" + cLocO + "|" + aLin[IC_ENDO] + "|" + cCodD + "|" + cLocD + "|" + aLin[IC_ENDD] + "|" + ;
                    aLin[IC_LOTE] + "|" + aLin[IC_LOTED] + "|" + cValToChar(nQtd))
    nPosV := aScan(aVistas, {|x| x[1] == cChave})
    If nPosV > 0
        AddErro(aErros, aLin, "Linha duplicada (igual a linha " + cValToChar(aVistas[nPosV][2]) + " do arquivo).")
        Loop
    EndIf
    aAdd(aVistas, {cChave, aLin[IC_NLIN]})

    // ---- ORIGEM: lote
    cLoteOR := ""
    If lLoteO
        aSL := SaldoLote(cCodO, cLocO, aLin[IC_LOTE])
        If aSL[1] == 0
            AddErro(aErros, aLin, "Lote [" + aLin[IC_LOTE] + "] nao encontrado para o produto " + cCodO + ;
                                  " no armazem " + cLocO + ". Se o lote comeca com zero, formate a coluna como Texto no Excel.")
        ElseIf aSL[1] == 2
            AddErro(aErros, aLin, "Lote [" + aLin[IC_LOTE] + "] ambiguo no armazem " + cLocO + ;
                                  ": existe mais de um lote parecido. Digite o lote exatamente como no sistema.")
        Else
            cLoteOR := aSL[2]
            aLin[IC_DTVAL] := aSL[4]
            cChave := cCodO + "|" + cLocO + "|" + Upper(AllTrim(cLoteOR))
            nAnt   := AcumGet(aAcLot, cChave)
            If Round(nAnt + nQtd, nDec) > Round(aSL[3], nDec)
                AddErro(aErros, aLin, "Saldo insuficiente no lote " + AllTrim(cLoteOR) + " (armazem " + cLocO + "): disponivel " + ;
                                      cValToChar(Round(aSL[3], nDec)) + ", solicitado (com as linhas anteriores do arquivo) " + ;
                                      cValToChar(Round(nAnt + nQtd, nDec)) + ".")
            Else
                AcumSoma(aAcLot, cChave, nQtd)
            EndIf
        EndIf
    EndIf
    aLin[IC_LOTEOR] := cLoteOR

    // ---- ORIGEM: endereco
    cEndOR := ""
    If lEndO
        cEndOR := EndExiste(cLocO, aLin[IC_ENDO])
        If Empty(cEndOR)
            AddErro(aErros, aLin, "Endereco de origem [" + aLin[IC_ENDO] + "] nao cadastrado no armazem " + cLocO + ".")
        ElseIf !lLoteO .Or. !Empty(cLoteOR)
            aSE := SaldoEnd(cCodO, cLocO, aLin[IC_ENDO], cLoteOR, lLoteO)
            If aSE[1] == 0
                AddErro(aErros, aLin, "Sem saldo do produto " + cCodO + TxtLote(lLoteO, cLoteOR) + " no endereco [" + ;
                                      aLin[IC_ENDO] + "] do armazem " + cLocO + ".")
            ElseIf aSE[1] == 2
                AddErro(aErros, aLin, "Endereco [" + aLin[IC_ENDO] + "] ambiguo no armazem " + cLocO + ".")
            Else
                cEndOR := aSE[2]
                cChave := cCodO + "|" + cLocO + "|" + Upper(AllTrim(cEndOR)) + "|" + Upper(AllTrim(cLoteOR))
                nAnt   := AcumGet(aAcEnd, cChave)
                If Round(nAnt + nQtd, nDec) > Round(aSE[3], nDec)
                    AddErro(aErros, aLin, "Saldo insuficiente no endereco " + AllTrim(cEndOR) + " (armazem " + cLocO + "): disponivel " + ;
                                          cValToChar(Round(aSE[3], nDec)) + ", solicitado (com as linhas anteriores do arquivo) " + ;
                                          cValToChar(Round(nAnt + nQtd, nDec)) + ".")
                Else
                    AcumSoma(aAcEnd, cChave, nQtd)
                EndIf
            EndIf
        EndIf
    EndIf
    aLin[IC_ENDOR] := cEndOR

    // ---- ORIGEM: sem controle de lote nem de endereco -> saldo do armazem (SB2)
    If !lLoteO .And. !lEndO
        aSB2 := SaldoB2(cCodO, cLocO)
        If !aSB2[1]
            AddErro(aErros, aLin, "Produto " + cCodO + " sem saldo no armazem " + cLocO + ".")
        Else
            cChave := cCodO + "|" + cLocO
            nAnt   := AcumGet(aAcB2, cChave)
            If Round(nAnt + nQtd, nDec) > Round(aSB2[2], nDec)
                AddErro(aErros, aLin, "Saldo insuficiente do produto " + cCodO + " no armazem " + cLocO + ": disponivel " + ;
                                      cValToChar(Round(aSB2[2], nDec)) + ", solicitado (com as linhas anteriores do arquivo) " + ;
                                      cValToChar(Round(nAnt + nQtd, nDec)) + ".")
            Else
                AcumSoma(aAcB2, cChave, nQtd)
            EndIf
        EndIf
    EndIf

    // ---- DESTINO: endereco
    cEndDR := ""
    If lEndD
        cEndDR := EndExiste(cLocD, aLin[IC_ENDD])
        If Empty(cEndDR)
            AddErro(aErros, aLin, "Endereco de destino [" + aLin[IC_ENDD] + "] nao cadastrado no armazem " + cLocD + ".")
        EndIf
    EndIf
    aLin[IC_ENDDR] := cEndDR

    // ---- DESTINO: lote (vazio = mesmo lote da origem)
    cLoteDR := ""
    aLin[IC_DTVALD] := aLin[IC_DTVAL]
    If lLoteD
        If Empty(aLin[IC_LOTED])
            cLoteDR := cLoteOR
        Else
            aSL := SaldoLote(cCodD, cLocD, aLin[IC_LOTED])
            If aSL[1] == 1
                cLoteDR := aSL[2]
                aLin[IC_DTVALD] := aSL[4]
            ElseIf aSL[1] == 2
                AddErro(aErros, aLin, "Lote destino [" + aLin[IC_LOTED] + "] ambiguo no armazem " + cLocD + ;
                                      ": digite o lote exatamente como no sistema.")
            Else
                // lote ainda nao existe no destino: segue como digitado
                cLoteDR := PadR(aLin[IC_LOTED], nTamLote)
            EndIf
        EndIf
    EndIf
    aLin[IC_LOTEDR] := cLoteDR

    // ---- origem igual ao destino
    If Len(aErros) == nErr0
        If cCodO == cCodD .And. cLocO == cLocD .And. Upper(AllTrim(cEndOR)) == Upper(AllTrim(cEndDR)) .And. ;
           Upper(AllTrim(cLoteOR)) == Upper(AllTrim(cLoteDR))
            AddErro(aErros, aLin, "Origem e destino identicos: nao ha o que transferir.")
        EndIf
    EndIf

    // ---- Qt 2a UM (so se o produto tem 2a UM e fator de conversao)
    If Len(aErros) == nErr0
        If !Empty(aProdO[PR_SEGUM]) .And. aProdO[PR_CONV] <> 0
            aLin[IC_QTD2] := ConvUM(cCodO, nQtd, 0, 2)
        EndIf
    EndIf
Next nI

Return Nil


/*/{Protheus.doc} TxtLote
    (Static) Texto auxiliar de mensagem: " lote X" quando o produto controla lote.
/*/
Static Function TxtLote(lLote, cLote)
Local cRet := ""

If lLote
    cRet := " lote " + AllTrim(cLote)
EndIf

Return cRet


/*/{Protheus.doc} ParseQtd
    (Static) Converte o texto da quantidade (decimal com virgula; aceita ponto
    como separador de milhar quando ha virgula). Devolve .F. se invalida.
/*/
Static Function ParseQtd(cTxt, nQtd)
Local cNum := AllTrim(cTxt)
Local cCh  := ""
Local lOk  := .T.
Local nI   := 0
Local nPts := 0

nQtd := 0
If Empty(cNum)
    Return .F.
EndIf

If "," $ cNum
    cNum := StrTran(cNum, ".", "")
    cNum := StrTran(cNum, ",", ".")
ElseIf "." $ cNum
    // ponto sem virgula e' ambiguo (milhar ou decimal): rejeita
    Return .F.
EndIf

For nI := 1 To Len(cNum)
    cCh := SubStr(cNum, nI, 1)
    If cCh == "."
        nPts++
    ElseIf !(cCh $ "0123456789")
        lOk := .F.
    EndIf
Next nI
If nPts > 1
    lOk := .F.
EndIf

If lOk
    nQtd := Val(cNum)
EndIf

Return lOk


Static Function SoDigitos(cTxt)
Local lRet := !Empty(cTxt)
Local nI   := 0

For nI := 1 To Len(cTxt)
    If !(SubStr(cTxt, nI, 1) $ "0123456789")
        lRet := .F.
        Exit
    EndIf
Next nI

Return lRet


Static Function TiraZeros(cTxt)
Local nI := 1

While nI <= Len(cTxt) .And. SubStr(cTxt, nI, 1) == "0"
    nI++
EndDo

Return SubStr(cTxt, nI)


/*/{Protheus.doc} NormLoc
    (Static) Normaliza o codigo do armazem: o Excel remove o zero a esquerda
    ("1" -> "01").
/*/
Static Function NormLoc(cLoc)

cLoc := AllTrim(cLoc)
If Len(cLoc) == 1 .And. SoDigitos(cLoc)
    cLoc := "0" + cLoc
EndIf

Return cLoc


Static Function ToNum(xVal)
Local nRet := 0

If ValType(xVal) == "N"
    nRet := xVal
ElseIf ValType(xVal) == "C"
    nRet := Val(xVal)
EndIf

Return nRet


/*/{Protheus.doc} QryAbre
    (Static) Executa uma consulta com parametros (todos caractere) via
    FWExecStatement e devolve o alias aberto. Quem chama fecha o alias.
/*/
Static Function QryAbre(cQuery, aParams)
Local oStmt  := FWExecStatement():New(cQuery)
Local cAlias := ""
Local nI     := 0

For nI := 1 To Len(aParams)
    oStmt:SetString(nI, aParams[nI])
Next nI

cAlias := oStmt:OpenAlias()
oStmt:Destroy()

Return cAlias


/*/{Protheus.doc} LoadLocais
    (Static) Codigos de armazem cadastrados (NNR).
/*/
Static Function LoadLocais()
Local aRet   := {}
Local cAlias := ""

cAlias := QryAbre("SELECT NNR_CODIGO FROM " + RetSqlName("NNR") + " WITH (NOLOCK) WHERE D_E_L_E_T_ = ' ' AND NNR_FILIAL = ?", {xFilial("NNR")})
While !(cAlias)->(Eof())
    aAdd(aRet, AllTrim((cAlias)->NNR_CODIGO))
    (cAlias)->(DbSkip())
EndDo
(cAlias)->(DbCloseArea())

Return aRet


/*/{Protheus.doc} BuscaProd
    (Static) Le o cadastro do produto (SB1) com cache. Tenta, na ordem: como
    digitado (maiusculo), como digitado, e - se so tem digitos e e' curto -
    completado com zeros a esquerda (codigos numericos tem 9 digitos; o Excel
    remove os zeros). Devolve {} se nao achar.
    @return aProd, Array, {cod, desc, um, segum, conv, rastro, localiza}
/*/
Static Function BuscaProd(cProd, aCache)
Local aRet   := {}
Local aCand  := {}
Local cAlias := ""
Local cDig   := AllTrim(cProd)
Local nI     := 0
Local nPos   := 0

If Empty(cDig)
    Return aRet
EndIf

nPos := aScan(aCache, {|x| x[1] == Upper(cDig)})
If nPos > 0
    Return aCache[nPos][2]
EndIf

aAdd(aCand, Upper(cDig))
If Upper(cDig) <> cDig
    aAdd(aCand, cDig)
EndIf
If SoDigitos(cDig) .And. Len(cDig) < TAM_CODNUM
    aAdd(aCand, PadL(cDig, TAM_CODNUM, "0"))
EndIf

For nI := 1 To Len(aCand)
    cAlias := QryAbre("SELECT B1_COD, B1_DESC, B1_UM, B1_SEGUM, B1_CONV, B1_RASTRO, B1_LOCALIZ FROM " + ;
                      RetSqlName("SB1") + " WITH (NOLOCK) WHERE D_E_L_E_T_ = ' ' AND B1_FILIAL = ? AND B1_COD = ?", {xFilial("SB1"), aCand[nI]})
    If !(cAlias)->(Eof())
        aRet := {(cAlias)->B1_COD, AllTrim((cAlias)->B1_DESC), (cAlias)->B1_UM, (cAlias)->B1_SEGUM, ;
                 ToNum((cAlias)->B1_CONV), AllTrim((cAlias)->B1_RASTRO), AllTrim((cAlias)->B1_LOCALIZ)}
    EndIf
    (cAlias)->(DbCloseArea())
    If !Empty(aRet)
        Exit
    EndIf
Next nI

aAdd(aCache, {Upper(cDig), aRet})

Return aRet


/*/{Protheus.doc} ColetaLote
    (Static) Le o resultado da consulta de lote para aRet {status, lote real,
    saldo, validade}. status: 0 = nao achou, 1 = um lote, 2 = ambiguo.
    Fecha o alias.
/*/
Static Function ColetaLote(cAlias, aRet)
Local nRows := 0

While !(cAlias)->(Eof())
    nRows++
    If nRows == 1
        aRet[2] := (cAlias)->B8_LOTECTL
        aRet[3] := ToNum((cAlias)->SALDO)
        aRet[4] := AllTrim((cAlias)->DTVALID)
    EndIf
    (cAlias)->(DbSkip())
EndDo
(cAlias)->(DbCloseArea())

If nRows == 1
    aRet[1] := 1
ElseIf nRows > 1
    aRet[1] := 2
EndIf

Return nRows


/*/{Protheus.doc} SaldoLote
    (Static) Localiza o lote do produto no armazem (SB8) - sem diferenciar
    maiusculas/minusculas nem espacos nas pontas - e devolve o saldo liquido
    (B8_SALDO - B8_EMPENHO). Se nao achar e o lote digitado for so numerico,
    tenta sem os zeros a esquerda (o Excel os remove).
    @return aRet, Array, {status (0/1/2), lote como gravado, saldo, validade AAAAMMDD}
/*/
Static Function SaldoLote(cCodProd, cLocal, cLote)
Local aRet    := {0, "", 0, ""}
Local cExpr   := "UPPER(LTRIM(RTRIM(B8_LOTECTL)))"
Local cLoteU  := Upper(AllTrim(cLote))
Local cSemZ   := ""
Local cBase   := ""
Local cAlias  := ""
Local nRows   := 0

cBase := "SELECT B8_LOTECTL, SUM(B8_SALDO - B8_EMPENHO) AS SALDO, MAX(B8_DTVALID) AS DTVALID FROM " + ;
         RetSqlName("SB8") + " WITH (NOLOCK) WHERE D_E_L_E_T_ = ' ' AND B8_FILIAL = ? AND B8_PRODUTO = ? AND B8_LOCAL = ? AND "

cAlias := QryAbre(cBase + cExpr + " = ? GROUP BY B8_LOTECTL", {xFilial("SB8"), cCodProd, cLocal, cLoteU})
nRows  := ColetaLote(cAlias, aRet)

If nRows == 0 .And. SoDigitos(cLoteU)
    cSemZ := TiraZeros(cLoteU)
    If !Empty(cSemZ)
        cAlias := QryAbre(cBase + "SUBSTRING(" + cExpr + ", PATINDEX('%[^0]%', " + cExpr + " + '.'), 20) = ? " + ;
                          "GROUP BY B8_LOTECTL", {xFilial("SB8"), cCodProd, cLocal, cSemZ})
        ColetaLote(cAlias, aRet)
    EndIf
EndIf

Return aRet


/*/{Protheus.doc} SaldoEnd
    (Static) Saldo liquido (BF_QUANT - BF_EMPENHO) do produto no endereco
    (SBF). Se o produto controla lote, considera so o lote informado.
    @return aRet, Array, {status (0/1/2), endereco como gravado, saldo}
/*/
Static Function SaldoEnd(cCodProd, cLocal, cEnd, cLoteReal, lComLote)
Local aRet    := {0, "", 0}
Local aPar    := {xFilial("SBF"), cCodProd, cLocal, Upper(AllTrim(cEnd))}
Local cQry    := ""
Local cAlias  := ""
Local nRows   := 0

cQry := "SELECT BF_LOCALIZ, SUM(BF_QUANT - BF_EMPENHO) AS SALDO FROM " + RetSqlName("SBF") + ;
        " WITH (NOLOCK) WHERE D_E_L_E_T_ = ' ' AND BF_FILIAL = ? AND BF_PRODUTO = ? AND BF_LOCAL = ? AND " + ;
        "UPPER(LTRIM(RTRIM(BF_LOCALIZ))) = ?"
If lComLote
    cQry += " AND BF_LOTECTL = ?"
    aAdd(aPar, cLoteReal)
EndIf
cQry += " GROUP BY BF_LOCALIZ"

cAlias := QryAbre(cQry, aPar)
While !(cAlias)->(Eof())
    nRows++
    If nRows == 1
        aRet[2] := (cAlias)->BF_LOCALIZ
        aRet[3] := ToNum((cAlias)->SALDO)
    EndIf
    (cAlias)->(DbSkip())
EndDo
(cAlias)->(DbCloseArea())

If nRows == 1
    aRet[1] := 1
ElseIf nRows > 1
    aRet[1] := 2
EndIf

Return aRet


/*/{Protheus.doc} EndExiste
    (Static) Endereco cadastrado (SBE) no armazem. Devolve o codigo como
    gravado, ou "" se nao existir.
/*/
Static Function EndExiste(cLocal, cEnd)
Local cRet   := ""
Local cAlias := ""

cAlias := QryAbre("SELECT BE_LOCALIZ FROM " + RetSqlName("SBE") + " WITH (NOLOCK) WHERE D_E_L_E_T_ = ' ' " + ;
                  "AND BE_FILIAL = ? AND BE_LOCAL = ? AND UPPER(LTRIM(RTRIM(BE_LOCALIZ))) = ?", ;
                  {xFilial("SBE"), cLocal, Upper(AllTrim(cEnd))})
If !(cAlias)->(Eof())
    cRet := (cAlias)->BE_LOCALIZ
EndIf
(cAlias)->(DbCloseArea())

Return cRet


/*/{Protheus.doc} SaldoB2
    (Static) Saldo disponivel do produto no armazem (SB2): atual - reserva -
    empenho - empenho de solicitacao ao armazem. Usado so para produto sem
    controle de lote nem de endereco.
    @return aRet, Array, {existe (logico), saldo}
/*/
Static Function SaldoB2(cCodProd, cLocal)
Local aRet   := {.F., 0}
Local cAlias := ""

cAlias := QryAbre("SELECT B2_QATU, B2_RESERVA, B2_QEMP, B2_QEMPSA FROM " + RetSqlName("SB2") + ;
                  " WITH (NOLOCK) WHERE D_E_L_E_T_ = ' ' AND B2_FILIAL = ? AND B2_COD = ? AND B2_LOCAL = ?", ;
                  {xFilial("SB2"), cCodProd, cLocal})
If !(cAlias)->(Eof())
    aRet[1] := .T.
    aRet[2] := ToNum((cAlias)->B2_QATU) - ToNum((cAlias)->B2_RESERVA) - ToNum((cAlias)->B2_QEMP) - ;
               ToNum((cAlias)->B2_QEMPSA)
EndIf
(cAlias)->(DbCloseArea())

Return aRet


Static Function AcumGet(aAc, cKey)
Local nPos := aScan(aAc, {|x| x[1] == cKey})
Local nRet := 0

If nPos > 0
    nRet := aAc[nPos][2]
EndIf

Return nRet


Static Function AcumSoma(aAc, cKey, nQtd)
Local nPos := aScan(aAc, {|x| x[1] == cKey})

If nPos > 0
    aAc[nPos][2] += nQtd
Else
    aAdd(aAc, {cKey, nQtd})
EndIf

Return Nil


/*/{Protheus.doc} TrataErros
    (Static) Gera o CSV de erros, entrega ao usuario e mostra um resumo.
/*/
Static Function TrataErros(aErros, cNomeCsv, cPastaCl, lSrvArq, cDirTmp)
Local cTxt    := ""
Local cDest   := ""
Local nI      := 0
Local nMostra := Min(Len(aErros), 8)

cDest := EntrErros(aErros, cNomeCsv, cPastaCl, lSrvArq, cDirTmp)

cTxt := cValToChar(Len(aErros)) + " erro(s) encontrado(s). Nenhuma linha foi carregada na grade." + CRLF + CRLF
For nI := 1 To nMostra
    If aErros[nI][1] == 0
        cTxt += "Arquivo: " + aErros[nI][12] + CRLF
    Else
        cTxt += "Linha " + cValToChar(aErros[nI][1]) + ": " + aErros[nI][12] + CRLF
    EndIf
Next nI
If Len(aErros) > nMostra
    cTxt += "... e mais " + cValToChar(Len(aErros) - nMostra) + " erro(s)." + CRLF
EndIf
cTxt += CRLF
If Empty(cDest)
    cTxt += "Nao foi possivel entregar o arquivo com a lista completa de erros. Acione a TI."
Else
    cTxt += "Lista completa de erros: " + cDest
EndIf

MsgStop(cTxt, "Importar CSV - erros encontrados")

Return Nil


Static Function CsvQuote(cTxt)
Local cAsp := Chr(34)
Local cRet := cTxt

If CSV_SEP $ cRet .Or. cAsp $ cRet
    cRet := cAsp + StrTran(cRet, cAsp, cAsp + cAsp) + cAsp
EndIf

Return cRet


/*/{Protheus.doc} EntrErros
    (Static) Grava o CSV de erros numa pasta temporaria do servidor e o entrega
    ao usuario:
      1) CpyS2T  -> pasta do CSV de origem no PC (Desktop / Web-Agent);
      2) CpyS2TW -> download pelo navegador (WebApp sem Web-Agent);
      3) CpyS2T  -> pasta temporaria do PC (ultimo recurso).
    O arquivo do servidor e' sempre apagado no final.
    @return cDest, Caractere, onde o arquivo ficou ("" se nao entregou)
/*/
Static Function EntrErros(aErros, cNomeCsv, cPastaCl, lSrvArq, cDirTmp)
Local oWriter  := Nil
Local cNomeArq := ""
Local cArqSrv  := ""
Local cDest    := ""
Local cLinha   := ""
Local nI       := 0

If Empty(cDirTmp)
    Return ""
EndIf

cNomeArq := cNomeCsv + "_ERROS_" + DtoS(Date()) + "_" + StrTran(Time(), ":", "") + ".csv"
cArqSrv  := cDirTmp + "\" + cNomeArq

oWriter := FWFileWriter():New(cArqSrv, .T.)
If !oWriter:Create()
    Return ""
EndIf

oWriter:Write("Linha CSV;Prod.Orig;Armazem Orig;Endereco Orig;Prod.Destino;Armazem Destino;Endereco Destino;" + ;
              "Lote;Quantidade;Lote Destino;Justif.;Erro" + CRLF)
For nI := 1 To Len(aErros)
    cLinha := cValToChar(aErros[nI][1]) + CSV_SEP + CsvQuote(aErros[nI][2]) + CSV_SEP + CsvQuote(aErros[nI][3]) + CSV_SEP + ;
              CsvQuote(aErros[nI][4]) + CSV_SEP + CsvQuote(aErros[nI][5]) + CSV_SEP + CsvQuote(aErros[nI][6]) + CSV_SEP + ;
              CsvQuote(aErros[nI][7]) + CSV_SEP + CsvQuote(aErros[nI][8]) + CSV_SEP + CsvQuote(aErros[nI][9]) + CSV_SEP + ;
              CsvQuote(aErros[nI][10]) + CSV_SEP + CsvQuote(aErros[nI][11]) + CSV_SEP + CsvQuote(aErros[nI][12])
    oWriter:Write(cLinha + CRLF)
Next nI
oWriter:Close()

cDest := EntregaArq(cArqSrv, cNomeArq, cPastaCl, lSrvArq)

If File(cArqSrv)
    FErase(cArqSrv)
EndIf

Return cDest


/*/{Protheus.doc} EntregaArq
    (Static) Entrega ao usuario um arquivo gerado no servidor:
      1) CpyS2T  -> pasta informada no PC (Desktop / Web-Agent), se houver;
      2) CpyS2TW -> download pelo navegador (WebApp sem Web-Agent);
      3) CpyS2T  -> pasta temporaria do PC (ultimo recurso).
    Nao apaga o arquivo do servidor (quem chama apaga).
    @return cDest, Caractere, onde o arquivo ficou ("" se nao entregou)
/*/
Static Function EntregaArq(cArqSrv, cNomeArq, cPastaCl, lSrvArq)
Local cDest  := ""
Local cTmpCl := ""
Local bErro  := Nil
Local nRet   := -1
Local lOk    := .F.

// 1) pasta do CSV de origem, no PC do usuario
If !lSrvArq .And. !Empty(cPastaCl)
    bErro := ErrorBlock({|e| Break(e)})
    Begin Sequence
        lOk := CpyS2T(cArqSrv, cPastaCl, .F., .F.)
    Recover
        lOk := .F.
    End Sequence
    ErrorBlock(bErro)
    If lOk
        cDest := cPastaCl + cNomeArq
    EndIf
EndIf

// 2) WebApp sem Web-Agent: download pelo navegador
If !lOk
    bErro := ErrorBlock({|e| Break(e)})
    Begin Sequence
        nRet := CpyS2TW(cArqSrv, .T.)
    Recover
        nRet := -9
    End Sequence
    ErrorBlock(bErro)
    If nRet == 0
        lOk   := .T.
        cDest := cNomeArq + " (baixado pelo navegador)"
    EndIf
EndIf

// 3) pasta temporaria do PC
If !lOk
    bErro := ErrorBlock({|e| Break(e)})
    Begin Sequence
        cTmpCl := GetTempPath()
        lOk    := CpyS2T(cArqSrv, cTmpCl, .F., .F.)
    Recover
        lOk := .F.
    End Sequence
    ErrorBlock(bErro)
    If lOk
        cDest := cTmpCl + cNomeArq
    EndIf
EndIf

If File(cArqSrv)
    FErase(cArqSrv)
EndIf

Return cDest


/*/{Protheus.doc} PreencheGr
    (Static) Preenche a grade da MATA261 com as linhas validadas. A primeira
    linha usa a linha vazia que ja existe; as demais sao copias dela (mantem
    os valores padrao de colunas como Alias WT / Recno WT). O aCols e' alterado
    no proprio array - nunca reatribuido - para nao perder a referencia da grade.
    @return nCarga, Numerico, linhas carregadas
/*/
Static Function PreencheGr(aLinhas, aPos)
Local aTpl   := aClone(aCols[1])
Local aRow   := {}
Local aLin   := {}
Local nI     := 0
Local nUlt   := Len(aTpl)

aTpl[nUlt] := .F.

For nI := 1 To Len(aLinhas)
    aLin := aLinhas[nI]
    aRow := aClone(aTpl)

    SetCel(aRow, aPos[GP_PRODO], aLin[IC_CODO])
    SetCel(aRow, aPos[GP_DESCO], aLin[IC_DESCO])
    SetCel(aRow, aPos[GP_UMO],   aLin[IC_UMO])
    SetCel(aRow, aPos[GP_LOCO],  aLin[IC_LOCO])
    SetCel(aRow, aPos[GP_ENDO],  aLin[IC_ENDOR])
    SetCel(aRow, aPos[GP_PRODD], aLin[IC_CODD])
    SetCel(aRow, aPos[GP_DESCD], aLin[IC_DESCD])
    SetCel(aRow, aPos[GP_UMD],   aLin[IC_UMD])
    SetCel(aRow, aPos[GP_LOCD],  aLin[IC_LOCD])
    SetCel(aRow, aPos[GP_ENDD],  aLin[IC_ENDDR])
    SetCel(aRow, aPos[GP_LOTE],  aLin[IC_LOTEOR])
    SetCel(aRow, aPos[GP_LOTED], aLin[IC_LOTEDR])
    SetCel(aRow, aPos[GP_QTD],   aLin[IC_QTD])
    SetCel(aRow, aPos[GP_QTD2],  aLin[IC_QTD2])
    SetCel(aRow, aPos[GP_JUST],  aLin[IC_JUST])
    SetData(aRow, aPos[GP_VAL],  aLin[IC_DTVAL])
    SetData(aRow, aPos[GP_VALD], aLin[IC_DTVALD])

    If nI == 1
        aCols[1] := aRow
    Else
        aAdd(aCols, aRow)
    EndIf
Next nI

If Type("N") == "N"
    N := 1
EndIf

AtualGrid()

Return Len(aLinhas)


/*/{Protheus.doc} SetCel
    (Static) Grava um valor na celula da linha (se a coluna existe na grade);
    caractere e' ajustado ao tamanho da coluna.
/*/
Static Function SetCel(aRow, nPos, xVal)

If nPos > 0
    If ValType(xVal) == "C"
        xVal := PadR(xVal, aHeader[nPos][4])
    EndIf
    aRow[nPos] := xVal
EndIf

Return Nil


/*/{Protheus.doc} SetData
    (Static) Grava uma data (texto AAAAMMDD) na celula, respeitando o tipo da
    coluna (Data ou Caractere).
/*/
Static Function SetData(aRow, nPos, cDt)

If nPos > 0
    If aHeader[nPos][8] == "D"
        If Empty(cDt)
            aRow[nPos] := CToD("")
        Else
            aRow[nPos] := SToD(cDt)
        EndIf
    Else
        aRow[nPos] := PadR(cDt, aHeader[nPos][4])
    EndIf
EndIf

Return Nil


/*/{Protheus.doc} AtualGrid
    (Static) Atualiza a grade na tela. O nome do objeto da grade nao e'
    documentado, entao tenta oGetDados e GetDRefresh() protegidos por
    tratamento de erro.
/*/
Static Function AtualGrid()
Local bErro := ErrorBlock({|e| Break(e)})

Begin Sequence
    If Type("oGetDados") == "O"
        oGetDados:Refresh()
    EndIf
Recover
End Sequence

Begin Sequence
    GetDRefresh()
Recover
End Sequence

ErrorBlock(bErro)

Return Nil


/*/{Protheus.doc} LogImp
    (Static) Uma linha de auditoria no console do AppServer (FWLogMsg).
/*/
Static Function LogImp(cMsg)

FWLogMsg("INFO", , "M261BCHOI", "TRANSF261", "IMPCSV", "001", cMsg, 0, 0, {})

Return Nil
