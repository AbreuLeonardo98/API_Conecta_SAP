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
        private readonly string _schema;

        public TransferenciaService(SapConnectionManager connectionManager, Microsoft.Extensions.Configuration.IConfiguration configuration)
        {
            _connectionManager = connectionManager;
            _configuration = configuration;
            _schema = _configuration["SapSettings:CompanyDB"] ?? "YOUR_COMPANY_DB_NAME";
        }

        private ADODB.Recordset ExecuteHanaQuery(string tSQL)
        {
            ADODB.Connection cn = new ADODB.Connection();
            string cnStrSQL = _configuration.GetConnectionString("HanaDbConnection") ?? "DSN=YOUR_DSN_NAME;UID=YOUR_DB_USER;PWD=YOUR_DB_PASSWORD;";
            cn.Open(cnStrSQL);
            cn.CommandTimeout = 360;
            ADODB.Recordset rs = cn.Execute(tSQL, out object rowsAffected);
            return rs;
        }

        public List<Transfer> GetTransferenciaGarante()
        {
            List<Transfer> transfers = new List<Transfer>();
            string tSQL = $@"select w.""ItemCode"" Cod, 			
                 		i.""ItemName"" Item, 
                 		i.""SuppCatNum"" CodFor, 
                        i.""CodeBars"" CodeBars,
                        i.""U_CDBARRACAIXA"" Caixa,
                 		To_int(sum(w.""OnHand"")) OnHand,
                        to_int(Coalesce(sum(w.""IsCommited""), 0)) IsCommited,
                        Coalesce(i.""PurFactor1"", 1) Fator,
                 		w.""WhsCode"" Est 
                   from {_schema}.""OITW"" w 
                  inner join {_schema}.""OITM"" i on i.""ItemCode"" = w.""ItemCode""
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
                  order by 6 desc, 1";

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
                             FROM {_schema}.OITM o 
                             INNER JOIN {_schema}.OITW o2 ON o2.""ItemCode"" = o.""ItemCode"" 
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
                   from SBH_SCAPOL.""OITW"" w 
                  inner join SBH_SCAPOL.""OITM"" i on i.""ItemCode"" = w.""ItemCode""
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
            string tSQL = $@"SELECT o.""ItemCode"", o.""SuppCatNum"", o.""ItemName"", COALESCE(o.""U_SEQUENCIA_PIC"", 0) Sequencia, COALESCE(o.""U_BLOCO_PIC"", 0) Bloco
                        FROM {_schema}.OITM o  WHERE (o.""ItemCode"" = '{itemCode}' OR o.""CodeBars"" = '{itemCode}' OR o.""U_CDBARRACAIXA"" = '{itemCode}')";

            var rs = ExecuteHanaQuery(tSQL);

            if (!rs.EOF)
            {
                DadosProduto produto = new DadosProduto();
                produto.ItemCode = rs.Fields["ItemCode"].Value.ToString();
                produto.ItemName = rs.Fields["ItemName"].Value.ToString();
                produto.SuppCatNum = rs.Fields["SuppCatNum"].Value.ToString();
                produto.Picking = "Bloco " + rs.Fields["Bloco"].Value.ToString() + "- Seq " + rs.Fields["Sequencia"].Value.ToString();
                produto.ItemCode += " / " + produto.SuppCatNum;
                return produto;
            }
            return null;
        }


        public DadosEstoque GetDadosEstoque(string Codigo)
        {
            string tSQL = $@"SELECT ""WhsCode"", ""WhsName"", ""U_BarCode"" FROM {_schema}.OWHS o  WHERE ""U_BarCode"" =  '{Codigo}' ";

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


        public List<EstoqueOrigem> GetDadosOrigem(string itemCode, string tipoOperacao)
        {
            List<EstoqueOrigem> estOrigList = new List<EstoqueOrigem>();
            string tSQL = "";
            if (tipoOperacao == "DISTRIBUI")
            {
                tSQL = $@"SELECT o.""WhsCode"" EST, o.""WhsName"" , CEIL(To_INT(TO_INT(o2.""OnHand"") / TO_INT(o3.""PurFactor1""))) QTD, 
                            TO_VARCHAR(o2.""U_Validade"", 'DD/MM/YYYY') Validade, o.""U_BarCode""
                        FROM {_schema}.""OWHS"" o 
                        INNER JOIN {_schema}.""OITW"" o2 ON o.""WhsCode"" = o2.""WhsCode"" 
                        INNER JOIN {_schema}.""OITM"" o3 ON o2.""ItemCode"" = o3.""ItemCode"" 
                        INNER JOIN {_schema}.""ITM1"" i  ON o3.""ItemCode"" = i.""ItemCode"" AND i.""PriceList"" = 9
                        WHERE (o3.""ItemCode"" = '{itemCode}' or o3.""CodeBars"" = '{itemCode}' OR o3.""U_CDBARRACAIXA"" = '{itemCode}')
                        AND o.""WhsCode"" IN ('01')
                        AND o2.""OnHand"" > 0
                        ORDER BY Validade desc, 1";
            }
            else
            {
                tSQL = $@"SELECT o.""WhsCode"" EST, o.""WhsName"" , CEIL(To_INT(TO_INT(o2.""OnHand"") / TO_INT(o3.""PurFactor1""))) QTD, 
                            TO_VARCHAR(o2.""U_Validade"", 'DD/MM/YYYY') Validade, o.""U_BarCode""
                        FROM {_schema}.""OWHS"" o 
                        INNER JOIN {_schema}.""OITW"" o2 ON o.""WhsCode"" = o2.""WhsCode"" 
                        INNER JOIN {_schema}.""OITM"" o3 ON o2.""ItemCode"" = o3.""ItemCode"" 
                        INNER JOIN {_schema}.""ITM1"" i  ON o3.""ItemCode"" = i.""ItemCode"" AND i.""PriceList"" = 9
                        WHERE (o3.""ItemCode"" = '{itemCode}' or o3.""CodeBars"" = '{itemCode}' OR o3.""U_CDBARRACAIXA"" = '{itemCode}')
                        AND o2.""OnHand"" > 0
                        ORDER BY Validade desc, 1";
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
                     FROM {_schema}.""OWHS"" o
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
                    FROM {_schema}.""OITM"" m
                    INNER JOIN {_schema}.""OITW"" o ON m.""ItemCode"" = o.""ItemCode"" 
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
                    FROM {_schema}.""OITM"" m
                    INNER JOIN {_schema}.""OITW"" o ON m.""ItemCode"" = o.""ItemCode""  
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
            string tSQL = $@"SELECT o.""WhsCode"", o.""U_BarCode"", TO_VARCHAR(o2.""U_Validade"", 'dd/MM/yyyy') Validade FROM {_schema}.OWHS o 
                          INNER JOIN {_schema}.OITW o2 ON o2.""WhsCode"" = o.""WhsCode""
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
            string tSQL = $@"SELECT To_int(o.""OnHand"") OnHand, Coalesce(i.""PurFactor1"", 1) PurFactor1
                        FROM {_schema}.""OITW"" o
                        INNER JOIN {_schema}.""OITM"" i ON i.""ItemCode"" = o.""ItemCode""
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

            if (atualizarVencimento && transferencias.Count > 0 && transferencias[0].Vecto.HasValue)
            {
                stockTransfer.UserFields.Fields.Item("U_VALIDADE").Value = transferencias[0].Vecto.Value.ToString("yyyyMMdd");
            }

            stockTransfer.DocDate = DateTime.Now;
            stockTransfer.JournalMemo = "Transferência de Estoque.";
            stockTransfer.Comments = usuarioWindows;

            int lErrCode = stockTransfer.Add();

            if (lErrCode != 0)
            {
                company.GetLastError(out int erroCodigo, out string erroMensagem);
                throw new Exception("Erro ao criar a Transferência de estoque. Código: " + erroCodigo + ", " + erroMensagem);
            }
        }
    }
}
