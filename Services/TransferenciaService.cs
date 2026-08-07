using SAPbobsCOM;
using System;
using System.Collections.Generic;
using TI_Picking.API.Models;

namespace TI_Picking.API.Services
{
    public class TransferenciaService
    {
        private readonly SapConnectionManager _connectionManager;
        private readonly Microsoft.Extensions.Configuration.IConfiguration _configuration;

        public TransferenciaService(SapConnectionManager connectionManager, Microsoft.Extensions.Configuration.IConfiguration configuration)
        {
            _connectionManager = connectionManager;
            _configuration = configuration;
        }

        private ADODB.Recordset ExecuteHanaQuery(string tSQL)
        {
            ADODB.Connection cn = new ADODB.Connection();
            string cnStrSQL = _configuration.GetConnectionString("HanaDbConnection") ?? "DSN=YOUR_DSN;UID=YOUR_USER;PWD=YOUR_PASSWORD;";
            cn.Open(cnStrSQL);
            cn.CommandTimeout = 360;
            ADODB.Recordset rs = cn.Execute(tSQL, out object rowsAffected);
            return rs;
        }

        public List<Transfer> GetTransferenciaGarante(bool considerarRotasBloqueadas = true)
        {
            List<Transfer> transfers = new List<Transfer>();
            string tSQL = "";

            if (considerarRotasBloqueadas)
            {
                tSQL = $@"select w.""ItemCode"" Cod, 			
                                 i.""ItemName"" Item, 
                                 i.""SuppCatNum"" CodFor, 
                                 i.""CodeBars"" CodeBars,
                                 i.""U_CDBARRACAIXA"" Caixa,
                                 To_int(sum(w.""OnHand"")) OnHand,
                                 to_int(Coalesce(sum(w.""IsCommited""), 0)) IsCommited,
                                 Coalesce(i.""PurFactor1"", 1) Fator,
                                 w.""WhsCode"" Est 
                            from ""OITW"" w 
                           inner join ""OITM"" i on i.""ItemCode"" = w.""ItemCode""
                           where w.""OnHand"" < w.""IsCommited"" 
                             and w.""IsCommited""  > 0 
                             and i.""U_EnviaPalm"" = 'S'
                           group by w.""ItemCode"", 
                                 i.""ItemName"",  
                                 i.""SuppCatNum"",  
                                 i.""CodeBars"",
                                 i.""U_CDBARRACAIXA"",
                                 w.""WhsCode"",
                                 w.""OnHand"" ,
                                 w.""IsCommited"",
                                 i.""PurFactor1""
                           order by w.""WhsCode"" ASC, 6 desc, 1";
            }
            else
            {
                tSQL = $@"select w.""ItemCode"" Cod, 			
                                 i.""ItemName"" Item, 
                                 i.""SuppCatNum"" CodFor, 
                                 i.""CodeBars"" CodeBars,
                                 i.""U_CDBARRACAIXA"" Caixa,
                                 To_int(w.""OnHand"") OnHand,
                                 To_int(Coalesce(comm.IsCommited, 0)) IsCommited,
                                 Coalesce(i.""PurFactor1"", 1) Fator,
                                 w.""WhsCode"" Est 
                            from ""OITW"" w 
                           inner join ""OITM"" i on i.""ItemCode"" = w.""ItemCode""
                           inner join (
                                 select r.""ItemCode"", r.""WhsCode"", sum(r.""OpenQty"") as IsCommited
                                   from ""RDR1"" r
                                  inner join ""ORDR"" o on o.""DocEntry"" = r.""DocEntry""
                                  where o.""DocStatus"" = 'O'
                                    and r.""LineStatus"" = 'O'
                                    and o.""U_Viagem"" not in (SELECT ""Code"" from ""@LA_ROTA"" where ""U_BloqSep"" = 1 )
                                  group by r.""ItemCode"", r.""WhsCode""
                           ) comm on comm.""ItemCode"" = w.""ItemCode"" and comm.""WhsCode"" = w.""WhsCode""
                           where w.""OnHand"" < comm.IsCommited 
                             and comm.IsCommited > 0 
                             and i.""U_EnviaPalm"" = 'S'
                           order by w.""WhsCode"" ASC, 6 desc, 1";
            }

            var rs = ExecuteHanaQuery(tSQL);

            while (!rs.EOF)
            {
                Transfer transferencia = new Transfer();
                transferencia.COD = rs.Fields["Cod"].Value.ToString();
                transferencia.Item = rs.Fields["Item"].Value.ToString();
                transferencia.CODFOR = rs.Fields["CODFOR"].Value.ToString();
                transferencia.EST = rs.Fields["EST"].Value.ToString();
                transferencia.CodeBars = rs.Fields["CodeBars"].Value.ToString();
                transferencia.caixa = rs.Fields["Caixa"].Value.ToString();
                transferencia.QtCaixa = Convert.ToDouble(rs.Fields["Fator"].Value);
                double onHand = Convert.ToDouble(rs.Fields["OnHand"].Value);
                double isCommited = Convert.ToDouble(rs.Fields["IsCommited"].Value);
                transferencia.QTD = onHand - isCommited;

                if (transferencia.QTD < 0)
                {
                    transferencia.QTD = Math.Ceiling(transferencia.QTD) * -1;
                }

                transfers.Add(transferencia);
                rs.MoveNext();
            }

            return transfers;
        }

        public List<EstoqueCompleta> GetTransferenciaCompleta()
        {
            List<EstoqueCompleta> estOrigList = new List<EstoqueCompleta>();
            string tSQL = $@"  SELECT o.""ItemCode"" COD, o.""ItemName"", o.""U_Est_Min"", o.""U_Est_Max"", o.""OnHand"", o2.""WhsCode"", 
                             o.""CodeBars"" CodeBars, o.""U_CDBARRACAIXA"" Caixa,
                             TO_INT(o.""U_Est_Max"" - o2.""OnHand"") Reab
                             FROM OITM o 
                             INNER JOIN OITW o2 ON o2.""ItemCode"" = o.""ItemCode"" 
                             WHERE o.""U_Est_Min"" > o2.""OnHand"" 
                             AND o2.""WhsCode"" IN ('03','05','08', '09', '10')
                             AND o.""SellItem"" = 'Y'
                             AND o.""OnHand"" > 0";

            var rs = ExecuteHanaQuery(tSQL);

            while (!rs.EOF)
            {
                EstoqueCompleta estOrig = new EstoqueCompleta();
                estOrig.WhsCode = rs.Fields["WhsCode"].Value.ToString();
                estOrig.Reabastece = Convert.ToDouble(rs.Fields["Reab"].Value);
                estOrig.COD = rs.Fields["COD"].Value.ToString();
                estOrig.ItemName = rs.Fields["ItemName"].Value.ToString();
                estOrig.CodeBars = rs.Fields["CodeBars"].Value.ToString();
                estOrig.caixa = rs.Fields["Caixa"].Value.ToString();

                estOrigList.Add(estOrig);
                rs.MoveNext();
            }

            return estOrigList;
        }

        public List<EstoqueDistribui> GetTransferenciaDistribui()
        {
            List<EstoqueDistribui> transfers = new List<EstoqueDistribui>();
            string tSQL = $@"select w.""ItemCode"" Cod, 			
                 		i.""ItemName"" Item, 
                 		i.""SuppCatNum"" CodFor, 
                        i.""CodeBars"" Codebars,
                        i.""U_CDBARRACAIXA"" Caixa,
                        i.""PurFactor1"" QtCaixa,
						w.""WhsCode"" Est,
                 		To_int(sum(w.""OnHand"" / i.""PurFactor1"")) QTD
                   from ""OITW"" w 
                  inner join ""OITM"" i on i.""ItemCode"" = w.""ItemCode""
                  where w.""WhsCode"" = '01'
                  	AND i.""U_EnviaPalm"" = 'S'
                  	AND i.""ItemName""  NOT LIKE 'PDV%'                  	
                    group by w.""ItemCode"", 
                 		i.""ItemName"",  
                 		i.""SuppCatNum"",  
                 		w.""WhsCode"",
                 		w.""OnHand"" ,
	                    w.""U_Validade"" ,
                        i.""CodeBars"" ,
                        i.""U_CDBARRACAIXA"",
                        i.""PurFactor1"" 
	              HAVING To_int(sum(w.""OnHand"" / i.""PurFactor1"")) > 0
                  order by 1";

            var rs = ExecuteHanaQuery(tSQL);

            while (!rs.EOF)
            {
                EstoqueDistribui transferencia = new EstoqueDistribui();
                transferencia.COD = rs.Fields["Cod"].Value.ToString();
                transferencia.ItemName = rs.Fields["Item"].Value.ToString();
                transferencia.CodFor = rs.Fields["CODFOR"].Value.ToString();
                transferencia.WhsCode = rs.Fields["EST"].Value.ToString();
                transferencia.QTD = Convert.ToDouble(rs.Fields["QTD"].Value);
                transferencia.QtCaixa = Convert.ToDouble(rs.Fields["QtCaixa"].Value);
                transferencia.caixa = rs.Fields["Caixa"].Value.ToString();
                transferencia.CodeBars = rs.Fields["CodeBars"].Value.ToString();

                transfers.Add(transferencia);
                rs.MoveNext();
            }

            return transfers;
        }

        public DadosProduto GetDadosProduto(string itemCode)
        {
            string tSQL = $@"SELECT o.""ItemCode"", o.""SuppCatNum"",o.""CodeBars"", o.""U_CDBARRACAIXA"" caixa, o.""PurFactor1"" qtCaixa,  o.""ItemName"", 
                                    COALESCE(o.""U_SEQUENCIA_PIC"", 0) Sequencia, COALESCE(o.""U_BLOCO_PIC"", 0) Bloco,
                                    COALESCE(o.""U_PickVe"", '') PickVe, COALESCE(o.""U_PickCa"", '') PickCa, COALESCE(o.""U_PickRoda"", '') PickRoda
                        FROM OITM o WHERE (o.""ItemCode"" = '{itemCode}' OR o.""CodeBars"" = '{itemCode}' OR o.""U_CDBARRACAIXA"" = '{itemCode}')";

            var rs = ExecuteHanaQuery(tSQL);

            if (!rs.EOF)
            {
                DadosProduto produto = new DadosProduto();
                produto.ItemCode = rs.Fields["ItemCode"].Value.ToString();
                produto.ItemName = rs.Fields["ItemName"].Value.ToString();
                produto.SuppCatNum = rs.Fields["SuppCatNum"].Value.ToString();
                
                int bloco = Convert.ToInt32(rs.Fields["Bloco"].Value);
                int seq = Convert.ToInt32(rs.Fields["Sequencia"].Value);
                produto.Picking = (bloco > 0 || seq > 0) ? $"Bloco {bloco} - Seq {seq}" : "";
                
                produto.ItemCode += " / " + produto.SuppCatNum;
                produto.CodeBars = rs.Fields["CodeBars"].Value.ToString();
                produto.QtCaixa = Convert.ToDouble(rs.Fields["qtCaixa"].Value);
                produto.Caixa = rs.Fields["caixa"].Value.ToString();
                produto.PickVe = rs.Fields["PickVe"].Value?.ToString() ?? "";
                produto.PickCa = rs.Fields["PickCa"].Value?.ToString() ?? "";
                produto.PickRoda = rs.Fields["PickRoda"].Value?.ToString() ?? "";
                return produto;
            }
            return null;
        }


        public DadosEstoque GetDadosEstoque(string Codigo)
        {
            string tSQL = $@"SELECT ""WhsCode"", ""WhsName"", ""U_BarCode"" FROM OWHS o  WHERE ""U_BarCode"" =  '{Codigo}' ";

            var rs = ExecuteHanaQuery(tSQL);

            if (!rs.EOF)
            {
                DadosEstoque estoque = new DadosEstoque();
                estoque.WhsCode = rs.Fields["WhsCode"].Value.ToString();
                estoque.Nome = rs.Fields["WhsName"].Value.ToString();
                estoque.Codigo = rs.Fields["U_BarCode"].Value.ToString();

                return estoque;
            }
            return null;
        }


        public List<EstoqueOrigem> GetDadosOrigem(string itemCode, string tipoOperacao, bool pedindoQuantidade = false)
        {
            List<EstoqueOrigem> estOrigList = new List<EstoqueOrigem>();
            string tSQL = "";
            if (tipoOperacao == "DISTRIBUI")
            {
                tSQL = $@"SELECT o.""WhsCode"" EST, o.""WhsName"" , CEIL(To_INT(TO_INT(o2.""OnHand"" - o2.""IsCommited"") / TO_INT(o3.""PurFactor1""))) QTD, 
                            TO_VARCHAR(o2.""U_Validade"", 'DD/MM/YYYY') Validade, o.""U_BarCode"",
                            CASE 
                                WHEN o.""WhsCode"" IN ('03', '10', '06', '12') THEN 
                                    COALESCE(
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(o3.""U_PickCa"", ''),
                                        NULLIF(o3.""U_PickVe"", '')
                                    )
                                WHEN o.""WhsCode"" = '08' THEN 
                                    COALESCE(
                                        NULLIF(o3.""U_PickVe"", ''),
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(o3.""U_PickCa"", '')
                                    )
                                WHEN o.""WhsCode"" = '09' THEN 
                                    COALESCE(
                                        NULLIF(o3.""U_PickCa"", ''),
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(o3.""U_PickVe"", '')
                                    )
                                ELSE 
                                    COALESCE(
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickCa"", ''),
                                        NULLIF(o3.""U_PickVe"", '')
                                    )
                            END AS Local
                        FROM ""OWHS"" o 
                        INNER JOIN ""OITW"" o2 ON o.""WhsCode"" = o2.""WhsCode"" 
                        INNER JOIN ""OITM"" o3 ON o2.""ItemCode"" = o3.""ItemCode"" 
                        INNER JOIN ""ITM1"" i  ON o3.""ItemCode"" = i.""ItemCode"" AND i.""PriceList"" = 9
                        WHERE (o3.""ItemCode"" = '{itemCode}' or o3.""CodeBars"" = '{itemCode}' OR o3.""U_CDBARRACAIXA"" = '{itemCode}')
                        AND o.""WhsCode"" IN ('01')
                        AND o2.""OnHand"" > 0
                        ORDER BY o2.""U_Validade"" ASC, 1";
            }
            else
            {
                string whereClause = pedindoQuantidade 
                    ? @"AND o.""WhsCode"" NOT IN ('03','09','10','08','15','05')" 
                    : "";

                tSQL = $@"SELECT o.""WhsCode"" EST, o.""WhsName"" , CEIL(To_INT(TO_INT(o2.""OnHand""-o2.""IsCommited"") / TO_INT(o3.""PurFactor1""))) QTD, 
                            TO_VARCHAR(o2.""U_Validade"", 'DD/MM/YYYY') Validade, o.""U_BarCode"",
                            CASE 
                                WHEN o.""WhsCode"" IN ('03', '10', '06', '12') THEN 
                                    COALESCE(
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(o3.""U_PickCa"", ''),
                                        NULLIF(o3.""U_PickVe"", '')
                                    )
                                WHEN o.""WhsCode"" = '08' THEN 
                                    COALESCE(
                                        NULLIF(o3.""U_PickVe"", ''),
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(o3.""U_PickCa"", '')
                                    )
                                WHEN o.""WhsCode"" = '09' THEN 
                                    COALESCE(
                                        NULLIF(o3.""U_PickCa"", ''),
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(o3.""U_PickVe"", '')
                                    )
                                ELSE 
                                    COALESCE(
                                        NULLIF(o3.""U_PickRoda"", ''),
                                        NULLIF(TRIM(COALESCE(TO_VARCHAR(o3.""U_BLOCO_PIC""), '') || ' / ' || COALESCE(TO_VARCHAR(o3.""U_SEQUENCIA_PIC""), '')), '/'),
                                        NULLIF(o3.""U_PickCa"", ''),
                                        NULLIF(o3.""U_PickVe"", '')
                                    )
                            END AS Local
                        FROM ""OWHS"" o 
                        INNER JOIN ""OITW"" o2 ON o.""WhsCode"" = o2.""WhsCode"" 
                        INNER JOIN ""OITM"" o3 ON o2.""ItemCode"" = o3.""ItemCode"" 
                        INNER JOIN ""ITM1"" i  ON o3.""ItemCode"" = i.""ItemCode"" AND i.""PriceList"" = 9
                        WHERE (o3.""ItemCode"" = '{itemCode}' or o3.""CodeBars"" = '{itemCode}' OR o3.""U_CDBARRACAIXA"" = '{itemCode}')
                        AND o2.""OnHand"" > 0
                        {whereClause}
                        ORDER BY o2.""U_Validade"" ASC, 1";
            }

            var rs = ExecuteHanaQuery(tSQL);

            while (!rs.EOF)
            {
                EstoqueOrigem estOrig = new EstoqueOrigem();
                estOrig.WhsName = rs.Fields["WhsName"].Value.ToString();
                estOrig.QTD = Convert.ToDouble(rs.Fields["QTD"].Value);
                estOrig.Validade = rs.Fields["Validade"].Value.ToString();
                estOrig.EST = rs.Fields["EST"].Value.ToString();
                estOrig.codeBrs = rs.Fields["U_BarCode"].Value.ToString();
                estOrig.Local = rs.Fields["Local"].Value?.ToString() ?? "";

                estOrigList.Add(estOrig);
                rs.MoveNext();
            }

            return estOrigList;
        }

        public List<EstoqueDestino> GetDadosDestinoCodBarras(string codBarras)
        {
            List<EstoqueDestino> estDestList = new List<EstoqueDestino>();
            string tSQL = $@"Select o.""WhsCode"" EST ,
                            o.""WhsName"" Descricao
                     FROM ""OWHS"" o
                     WHERE o.""U_BarCode"" = '{codBarras}'  ";

            var rs = ExecuteHanaQuery(tSQL);

            while (!rs.EOF)
            {
                EstoqueDestino destino = new EstoqueDestino();
                destino.EST = rs.Fields["EST"].Value.ToString();
                destino.Descricao = rs.Fields["Descricao"].Value.ToString();
                
                estDestList.Add(destino);
                rs.MoveNext();
            }
            return estDestList;
        }

        public List<EstoqueDestino> GetDadosDestinoItem(string itemCode, string tipoOperacao)
        {
            List<EstoqueDestino> estDestList = new List<EstoqueDestino>();
            string tSQL = "";

            if (tipoOperacao == "GARANTE")
            {
                tSQL = $@"SELECT  o.""WhsCode"" EST,
                        CEIL(TO_INT((o.""OnHand"" - o.""IsCommited"") / m.""PurFactor1"")) QTD 
                    FROM ""OITM"" m
                    INNER JOIN ""OITW"" o ON m.""ItemCode"" = o.""ItemCode"" 
                    WHERE (m.""ItemCode"" = '{itemCode}' or m.""CodeBars"" = '{itemCode}' OR m.""U_CDBARRACAIXA"" = '{itemCode}')
                    and o.""IsCommited""  > 0";

                var rs = ExecuteHanaQuery(tSQL);
                while (!rs.EOF)
                {
                    EstoqueDestino estDest = new EstoqueDestino();
                    double qtd = Convert.ToDouble(rs.Fields["QTD"].Value);
                    estDest.QTD = qtd < 0 ? qtd * -1 : qtd;
                    estDest.EST = rs.Fields["EST"].Value.ToString();
                    estDest.Descricao = "";
                    estDestList.Add(estDest);
                    rs.MoveNext();
                }
            }
            else if (tipoOperacao == "TROCA")
            {
                EstoqueDestino destino = new EstoqueDestino();
                destino.EST = "04";
                destino.Descricao = "TROCA";
                estDestList.Add(destino);
            }
            else if (tipoOperacao == "COMPLETA")
            {
                tSQL = $@"SELECT  o.""WhsCode"" EST,
                        CEIL(TO_INT((o.""OnHand"" - o.""IsCommited"") / m.""PurFactor1"")) QTD
                    FROM ""OITM"" m
                    INNER JOIN ""OITW"" o ON m.""ItemCode"" = o.""ItemCode""  
                    WHERE (m.""ItemCode"" = '{itemCode}' or m.""CodeBars"" = '{itemCode}' OR m.""U_CDBARRACAIXA"" = '{itemCode}')
                      AND o.""WhsCode"" IN ('03','05','08', '09', '10')
                      AND m.""U_Est_Min"" > o.""OnHand"" ";

                var rs = ExecuteHanaQuery(tSQL);
                while (!rs.EOF)
                {
                    EstoqueDestino estDest = new EstoqueDestino();
                    double qtd = Convert.ToDouble(rs.Fields["QTD"].Value);
                    estDest.QTD = qtd < 0 ? qtd * -1 : qtd;
                    estDest.EST = rs.Fields["EST"].Value.ToString();
                    estDest.Descricao = "";
                    estDestList.Add(estDest);
                    rs.MoveNext();
                }
            }
            
            return estDestList;
        }

        public List<EstoqueOrigem> GetDadosEstoqueOrigem(string codBarsOrig)
        {
            List<EstoqueOrigem> estoqueOrigemList = new List<EstoqueOrigem>();
            string tSQL = $@"SELECT o.""WhsCode"", o.""U_BarCode"", TO_VARCHAR(o2.""U_Validade"", 'dd/MM/yyyy') Validade FROM OWHS o 
                          INNER JOIN OITW o2 ON o2.""WhsCode"" = o.""WhsCode""
                        WHERE o.""U_BarCode"" = '{codBarsOrig}'";

            var rs = ExecuteHanaQuery(tSQL);
            if (!rs.EOF)
            {
                EstoqueOrigem estoqueOrigem = new EstoqueOrigem();
                estoqueOrigem.EST = rs.Fields["WhsCode"].Value.ToString();
                estoqueOrigem.Validade = rs.Fields["Validade"].Value.ToString();
                estoqueOrigemList.Add(estoqueOrigem);
            }
            return estoqueOrigemList;
        }

        public bool ValidarEstoqueOrigem(string itemCode, string whsCode, int quantidade)
        {
            string tSQL = $@"SELECT To_int(o.""OnHand"" - o.""IsCommited"") OnHand, Coalesce(i.""PurFactor1"", 1) PurFactor1
                        FROM ""OITW"" o
                        INNER JOIN ""OITM"" i ON i.""ItemCode"" = o.""ItemCode""
                        WHERE (i.""ItemCode"" = '{itemCode}' OR i.""CodeBars"" = '{itemCode}' OR i.""U_CDBARRACAIXA"" = '{itemCode}')
                          AND o.""WhsCode"" = '{whsCode}'";

            var rs = ExecuteHanaQuery(tSQL);
            if (!rs.EOF)
            {
                double onHand = Convert.ToDouble(rs.Fields["OnHand"].Value);
                double purFactor = Convert.ToDouble(rs.Fields["PurFactor1"].Value);
                
                if (purFactor == 0) purFactor = 1;

                double qtdNecessaria = quantidade * purFactor;
                
                return onHand >= qtdNecessaria;
            }
            return false;
        }

        public void ConfirmarTransferencia(string userSAP, string senhaSAP, string usuarioWindows, List<TransferenciaEstoque> transferencias, bool atualizarVencimento)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            SAPbobsCOM.StockTransfer stockTransfer = company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oStockTransfer);

            foreach (var transferencia in transferencias)
            {
                stockTransfer.Lines.FromWarehouseCode = transferencia.Origem;
                stockTransfer.Lines.WarehouseCode = transferencia.Destino;
                stockTransfer.Lines.ItemCode = transferencia.Material;
                stockTransfer.Lines.Quantity = transferencia.QTD;
                stockTransfer.Lines.Add();
            }


            stockTransfer.DocDate = DateTime.Now;
            stockTransfer.JournalMemo = "Transferência de Estoque.";
            stockTransfer.Comments = usuarioWindows;

            int lErrCode = stockTransfer.Add();

            if (lErrCode != 0)
            {
                company.GetLastError(out int erroCodigo, out string erroMensagem);

                // Tratamento específico para o erro de Item não cadastrado no depósito
                if (erroCodigo == -5002 && erroMensagem.Contains("not found in Warehouse"))
                {
                    bool resolveu = false;
                    try
                    {
                        SAPbobsCOM.Items oItem = (SAPbobsCOM.Items)company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems);
                        foreach (var transferencia in transferencias)
                        {
                            if (oItem.GetByKey(transferencia.Material))
                            {
                                bool precisaAtualizar = false;

                                // Verifica e adiciona o depósito de origem se faltar
                                bool origemExiste = false;
                                for (int i = 0; i < oItem.WhsInfo.Count; i++)
                                {
                                    oItem.WhsInfo.SetCurrentLine(i);
                                    if (oItem.WhsInfo.WarehouseCode == transferencia.Origem) origemExiste = true;
                                }
                                if (!origemExiste)
                                {
                                    oItem.WhsInfo.Add();
                                    oItem.WhsInfo.SetCurrentLine(oItem.WhsInfo.Count - 1);
                                    oItem.WhsInfo.WarehouseCode = transferencia.Origem;
                                    precisaAtualizar = true;
                                }

                                // Verifica e adiciona o depósito de destino se faltar
                                bool destinoExiste = false;
                                for (int i = 0; i < oItem.WhsInfo.Count; i++)
                                {
                                    oItem.WhsInfo.SetCurrentLine(i);
                                    if (oItem.WhsInfo.WarehouseCode == transferencia.Destino) destinoExiste = true;
                                }
                                if (!destinoExiste)
                                {
                                    oItem.WhsInfo.Add();
                                    oItem.WhsInfo.SetCurrentLine(oItem.WhsInfo.Count - 1);
                                    oItem.WhsInfo.WarehouseCode = transferencia.Destino;
                                    precisaAtualizar = true;
                                }

                                if (precisaAtualizar)
                                {
                                    int uRes = oItem.Update();
                                    if (uRes == 0) resolveu = true;
                                }
                            }
                        }

                        if (resolveu)
                        {
                            // Tenta criar a transferência novamente
                            lErrCode = stockTransfer.Add();
                            if (lErrCode != 0)
                            {
                                company.GetLastError(out erroCodigo, out erroMensagem);
                            }
                        }
                    }
                    catch
                    {
                        // Se falhar na tentativa de correção, vai jogar o erro original mais pra baixo
                    }
                }

                if (lErrCode != 0)
                {
                    throw new Exception("Erro ao criar a Transferência de estoque. Código: " + erroCodigo + ", " + erroMensagem);
                }
            }

            if (lErrCode == 0 && atualizarVencimento && transferencias.Count > 0 && transferencias[0].Vecto.HasValue)
            {
                foreach (var transferencia in transferencias)
                {
                    SAPbobsCOM.Items oItem = (SAPbobsCOM.Items)company.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems);
                    if (oItem.GetByKey(transferencia.Material))
                    {
                        bool atualizou = false;
                        for (int i = 0; i < oItem.WhsInfo.Count; i++)
                        {
                            oItem.WhsInfo.SetCurrentLine(i);
                            if (oItem.WhsInfo.WarehouseCode == transferencia.Destino)
                            {
                                oItem.WhsInfo.UserFields.Fields.Item("U_Validade").Value = transferencia.Vecto.Value;
                                atualizou = true;
                                break;
                            }
                        }
                        
                        if (atualizou)
                        {
                            int itemUpdateCode = oItem.Update();
                            if (itemUpdateCode != 0)
                            {
                                company.GetLastError(out int erroCodigoItem, out string erroMensagemItem);
                                throw new Exception("Transferência criada com sucesso, mas erro ao atualizar validade: " + erroMensagemItem);
                            }
                        }
                    }
                }
            }
        }

        public AtuPickItemResponse GetAtuPickItem(string codigo)
        {
            string tSQL = $@"select i.""ItemCode"", i.""ItemName"", i.""U_BLOCO_PIC"", i.""U_SEQUENCIA_PIC"", i.""U_CAPAC_PIC"", 
                                   coalesce(iw.""MinStock"", 0) as ""MinStock"", coalesce(iw.""MaxStock"", 0) as ""MaxStock"", 
                                   i.""U_PickVe"", i.""U_PickCa"", i.""U_PickRoda"" 
                              from ""OITM"" i 
                              left join ""OITW"" iw on i.""ItemCode"" = iw.""ItemCode"" and iw.""WhsCode"" = '03' 
                             where (i.""CodeBars"" = '{codigo}' or i.""U_CDBARRACAIXA"" = '{codigo}' or i.""ItemCode"" = '{codigo}') 
                               and i.""frozenFor"" = 'N'";

            var rs = ExecuteHanaQuery(tSQL);

            if (rs != null && !rs.EOF)
            {
                var item = new AtuPickItemResponse
                {
                    ItemCode = rs.Fields["ItemCode"].Value?.ToString() ?? "",
                    ItemName = rs.Fields["ItemName"].Value?.ToString() ?? "",
                    Bloco = rs.Fields["U_BLOCO_PIC"].Value?.ToString() ?? "",
                    Sequencia = rs.Fields["U_SEQUENCIA_PIC"].Value?.ToString() ?? "",
                    Capacidade = rs.Fields["U_CAPAC_PIC"].Value?.ToString() ?? "",
                    MinStock = Convert.ToDouble(rs.Fields["MinStock"].Value ?? 0),
                    MaxStock = Convert.ToDouble(rs.Fields["MaxStock"].Value ?? 0),
                    PickVer = rs.Fields["U_PickVe"].Value?.ToString() ?? "",
                    PickCar = rs.Fields["U_PickCa"].Value?.ToString() ?? "",
                    PickRoda = rs.Fields["U_PickRoda"].Value?.ToString() ?? ""
                };
                return item;
            }

            return null;
        }

        public void AtualizarAtuPick(AtuPickUpdateRequest request)
        {
            if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
            {
                throw new Exception("Usuário Windows é obrigatório.");
            }

            if (string.IsNullOrWhiteSpace(request.ItemCode))
            {
                throw new Exception("Código do item é obrigatório.");
            }

            ADODB.Connection cn = new ADODB.Connection();
            string userSap = "";
            string senhaSap = "";
            try
            {
                string cnStr = _configuration.GetConnectionString("HanaDbConnection") ?? "DSN=YOUR_DSN;UID=YOUR_USER;PWD=YOUR_PASSWORD;";
                cn.Open(cnStr);
                string tSQL = $@" Select ""U_usersap"",""U_senhasap"" from ""@TBUSUARIOS"" t where t.""U_userwindows"" = '{request.UsuarioWindows}' ";
                cn.CommandTimeout = 360;
                ADODB.Recordset rs = cn.Execute(tSQL, out object result);
                if (rs != null && !rs.EOF)
                {
                    userSap = rs.Fields["U_usersap"].Value.ToString();
                    senhaSap = rs.Fields["U_senhasap"].Value.ToString();
                }
                else
                {
                    throw new Exception("Usuário não mapeado com Usuário SAP na tabela @TBUSUARIOS");
                }
            }
            finally
            {
                if (cn.State == 1)
                    cn.Close();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(cn);
            }

            Company company = _connectionManager.GetConnection(userSap, senhaSap);
            SAPbobsCOM.Items items = (SAPbobsCOM.Items)company.GetBusinessObject(BoObjectTypes.oItems);

            if (!items.GetByKey(request.ItemCode))
            {
                throw new Exception($"Material '{request.ItemCode}' não localizado no SAP.");
            }

            items.UserFields.Fields.Item("U_BLOCO_PIC").Value = request.Bloco ?? "";
            items.UserFields.Fields.Item("U_SEQUENCIA_PIC").Value = request.Sequencia ?? "";
            items.UserFields.Fields.Item("U_CAPAC_PIC").Value = request.Capacidade ?? "";
            items.UserFields.Fields.Item("U_PickVe").Value = request.PickVer ?? "";
            items.UserFields.Fields.Item("U_PickCa").Value = request.PickCar ?? "";
            items.UserFields.Fields.Item("U_PickRoda").Value = request.PickRoda ?? "";

            bool whs03Encontrado = false;
            for (int i = 0; i < items.WhsInfo.Count; i++)
            {
                items.WhsInfo.SetCurrentLine(i);
                if (items.WhsInfo.WarehouseCode == "03")
                {
                    items.WhsInfo.MaximalStock = request.MaxStock;
                    items.WhsInfo.MinimalStock = request.MinStock;
                    whs03Encontrado = true;
                    break;
                }
            }

            if (!whs03Encontrado)
            {
                items.WhsInfo.Add();
                items.WhsInfo.SetCurrentLine(items.WhsInfo.Count - 1);
                items.WhsInfo.WarehouseCode = "03";
                items.WhsInfo.MaximalStock = request.MaxStock;
                items.WhsInfo.MinimalStock = request.MinStock;
            }

            if (items.Update() != 0)
            {
                string erro = company.GetLastErrorDescription();
                throw new Exception("Erro ao atualizar item no SAP: " + erro);
            }
        }
    }
}
