using SAPbobsCOM;
using System;
using System.Collections.Generic;
using TI_Picking.API.Models;

namespace TI_Picking.API.Services
{
    public class SapService
    {
        private readonly SapConnectionManager _connectionManager;
        private readonly Microsoft.Extensions.Configuration.IConfiguration _configuration;

        public SapService(SapConnectionManager connectionManager, Microsoft.Extensions.Configuration.IConfiguration configuration)
        {
            _connectionManager = connectionManager;
            _configuration = configuration;
        }

        public (string userSap, string senhaSap) Login(string usuarioWindows)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                string cnStr = _configuration.GetConnectionString("HanaDbConnection") ?? "DSN=YOUR_DSN;UID=YOUR_USER;PWD=YOUR_PASSWORD;";
                cn.Open(cnStr);
                string tSQL = $@" Select ""U_usersap"",""U_senhasap"" from ""@TBUSUARIOS"" t where t.""U_userwindows"" = '{usuarioWindows}' ";
                
                cn.CommandTimeout = 360;
                ADODB.Recordset rs = cn.Execute(tSQL, out object result);

                if (rs != null && !rs.EOF)
                {
                    string userSap = rs.Fields["U_usersap"].Value.ToString();
                    string senhaSap = rs.Fields["U_senhasap"].Value.ToString();
                    return (userSap, senhaSap);
                }
                else
                {
                    throw new Exception("Usuario não mapeado com Usuario SAP na tabela @TBUSUARIOS");
                }
            }
            finally
            {
                if (cn.State == 1)
                    cn.Close();
                System.Runtime.InteropServices.Marshal.ReleaseComObject(cn);
            }
        }

        public BasicResponse Logout(string usuarioWindows)
        {
            try
            {
                var (userSap, _) = Login(usuarioWindows);
                _connectionManager.Disconnect(userSap);
                return new BasicResponse { Success = true, Message = "Desconectado com sucesso" };
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao desconectar: {ex.Message}");
            }
        }

        public Pedido Insere(string userSAP, string senhaSAP, string usuario, string Deposito)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Pedido ped = new Pedido();

            Recordset QryF = null;
            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                // Busca picklist em andamento para esse usuario, mas excluindo os que foram abandonados (nome tem '/')
                QryF.DoQuery("SELECT p.\"OrderEntry\", p.\"AbsEntry\" FROM OPKL o INNER JOIN PKL1 p ON o.\"AbsEntry\" = p.\"AbsEntry\" WHERE \"Status\" = 'R' AND o.\"Name\" like '%" + usuario + "' AND o.\"Name\" NOT LIKE '%/'");

                if (QryF.EoF)
                {
                    Recordset QryF2 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                    if (Deposito.Equals("08"))
                    {
                        QryF2.DoQuery("SELECT top 1 \"DocEntry\" FROM V_PROXPEDSEP v " +
                            " WHERE \"U_SEPARA\" = '" + usuario + "' and \"WhsCode\" = '" + Deposito + "' " +
                            " and (0 = (select COUNT(*) from RDR1 where RDR1.\"WhsCode\" = '08' and \"LineStatus\" = 'O' and RDR1.\"DocEntry\" = v.\"DocEntry\")  " +
                            " or (0 <> (SELECT coalesce(max(\"TaMesa\"),0) Mesa FROM VT_SQL_MANAGER_KST024 where \"MPDoct\" = v.\"DocEntry\") " +
                            " and v.\"DocEntry\" not in (select distinct \"MPDoct\" from VT2_SQL_MANAGER_KST022)))" +
                            " and v.\"DocEntry\" in (select r1.\"DocEntry\" from RDR1 r1 where r1.\"PickStatus\" = 'N' and \"WhsCode\" = '" + Deposito + "' )" +
                            " order by \"U_PRIORIDADE\", \"PRI_ROTA\", \"U_PRIORI\", \"DocDueDate\", \"DocEntry\"");
                    }
                    else
                    {
                        QryF2.DoQuery("SELECT top 1 \"DocEntry\" FROM V_PROXPEDSEP v " +
                            " WHERE \"U_SEPARA\" = '" + usuario + "' and \"WhsCode\" = '" + Deposito + "' " +
                            " and v.\"DocEntry\" in (select r1.\"DocEntry\" from RDR1 r1 where r1.\"PickStatus\" = 'N' " +
                            " and \"WhsCode\" = '" + Deposito + "' and \"LineStatus\" <> 'C' and r1.\"DocEntry\" = v.\"DocEntry\") " +
                            " order by \"U_PRIORIDADE\", \"PRI_ROTA\", \"U_PRIORI\", \"DocDueDate\", \"DocEntry\"");
                    }

                    if (QryF2.EoF)
                        throw new Exception("Nenhum Pedido a ser separado no momento");

                    ped.DocEntry = (int)QryF2.Fields.Item("DocEntry").Value;
                    ped.Status = "Novo";
                    
                    Documents tbPedidos = (Documents)company.GetBusinessObject(BoObjectTypes.oOrders);
                    tbPedidos.GetByKey(ped.DocEntry);
                    
                    PickLists pick = (PickLists)company.GetBusinessObject(BoObjectTypes.oPickLists);
                    pick.Name = usuario;
                    pick.OwnerCode = 1;
                    pick.PickDate = DateTime.Now;
                    
                    Document_Lines lines = tbPedidos.Lines;
                    for (int i = 0; i < lines.Count; i++)
                    {
                        lines.SetCurrentLine(i);
                        if (lines.WarehouseCode.Equals(Deposito))
                        {
                            pick.Lines.OrderEntry = ped.DocEntry;
                            pick.Lines.OrderRowID = lines.LineNum;
                            pick.Lines.ReleasedQuantity = lines.Quantity;
                            pick.Lines.BaseObjectType = "17";

                            pick.Lines.Add();
                        }
                    }

                    if (pick.Add() != 0)
                    {
                        string err = company.GetLastErrorDescription();
                        if (err.Contains("Cannot add or update PickList"))
                        {
                            throw new Exception("Nenhum Pedido a ser separado no momento");
                        }
                        else
                        {
                            throw new Exception(err);
                        }
                    }
                    else
                    {
                        string newKey = company.GetNewObjectKey();
                        if (!string.IsNullOrEmpty(newKey))
                        {
                            ped.absEntry = Convert.ToInt32(newKey);
                        }

                        if (company.InTransaction)
                            company.EndTransaction(BoWfTransOpt.wf_Commit);
                    }
                }
                else
                {
                    ped.DocEntry = (int)QryF.Fields.Item("OrderEntry").Value;
                    ped.absEntry = (int)QryF.Fields.Item("AbsEntry").Value;
                    ped.Status = "Direcionado";
                }
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
            return ped;
        }

        public PickingResponse Popular(string userSAP, string senhaSAP, Pedido ped, string deposito, string localDeposito, string orderDeposito)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            List<Item> itens = new List<Item>();
            double qtProd = 0;
            double qtItens = 0;

            Recordset QryF = null;
            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                if (ped.Status.Equals("Novo"))
                {
                    QryF.DoQuery("SELECT o2.\"U_Num_Pedido\", " +
                        " p.\"AbsEntry\", sum(r.\"Quantity\") AS Quantity,o2.\"U_Viagem\", r.\"WhsCode\", (SELECT coalesce(max(\"TaMesa\"),0) Mesa FROM VT_SQL_MANAGER_KST024 where \"MPDoct\" = o2.\"DocEntry\") Mesa,  " +
                        " (SELECT count(distinct \"ItemCode\") FROM rdr1 p2 WHERE p2.\"PickIdNo\" = p.\"AbsEntry\" and p2.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\" Group by x.\"ItemCode\" ) ) AS QT," +
                        " o2.\"U_PistaN\", o.\"ItemCode\",o.\"SuppCatNum\", o.\"PurFactor1\", coalesce((select max(\"U_CodeBarsAlt\") from \"@S_CDAUT\" c where o.\"CodeBars\" = c.\"U_CodeBars\"),'') as U_CodeBarsAlt, coalesce((select max(\"U_Fator\") from \"@S_CDAUT\" c where o.\"CodeBars\" = c.\"U_CodeBars\"),'0') as U_Fator, " +
                        " o.\"ItemName\", o.\"CodeBars\" , o.\"U_CDBARRACAIXA\",  " + localDeposito + " AS Local, " +
                        " coalesce((SELECT \"Obs\" FROM \"V_Separacao_Itens_Novo\" s WHERE \"AbsEntry\" = "+ped.absEntry+" and s.\"ItemCode\" = o.\"ItemCode\"),'') as OBS " +
                        " FROM PKL1 p " +
                        " INNER JOIN RDR1 r ON p.\"OrderEntry\" = r.\"DocEntry\"  AND r.\"LineNum\" = p.\"OrderLine\"  " +
                        " INNER JOIN ORDR o2 ON r.\"DocEntry\" = o2.\"DocEntry\"  " +
                        " INNER JOIN OITM o ON o.\"ItemCode\"  = r.\"ItemCode\"  " +
                        " WHERE p.\"OrderEntry\" = " + ped.DocEntry + " AND r.\"WhsCode\" = '" + deposito + "' " +
                        " and r.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\" Group by x.\"ItemCode\" having sum(\"Qtd\") >= p.\"RelQtty\") " +
                        " and r.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\"  AND \"Qtd\" = -1)" +
                        " group by p.\"AbsEntry\", o2.\"U_Num_Pedido\", o2.\"U_Viagem\", o2.\"U_PistaN\", o.\"ItemCode\",o.\"SuppCatNum\", o.\"PurFactor1\"," +
                        " o.\"ItemName\", o.\"CodeBars\" , o.\"U_CDBARRACAIXA\",o2.\"DocEntry\",  o2.\"CardCode\", " + orderDeposito + ",r.\"WhsCode\"  " +
                        "  ORDER BY  " + orderDeposito + "");
                }
                else
                {
                    QryF.DoQuery("SELECT  o2.\"U_Num_Pedido\",  r.\"WhsCode\", (SELECT coalesce(max(\"TaMesa\"),0) Mesa FROM VT_SQL_MANAGER_KST024 where \"MPDoct\" = o2.\"DocEntry\") Mesa," +
                  " p.\"AbsEntry\", sum(r.\"Quantity\") AS Quantity,o2.\"U_Viagem\"," +
                  " (SELECT count(distinct \"ItemCode\") FROM rdr1 p2 WHERE p2.\"PickIdNo\" = p.\"AbsEntry\" and p2.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\" Group by x.\"ItemCode\") ) AS QT," +
                  " o2.\"U_PistaN\", o.\"ItemCode\",o.\"SuppCatNum\", o.\"PurFactor1\", coalesce((select max(\"U_CodeBarsAlt\") from \"@S_CDAUT\" c where o.\"CodeBars\" = c.\"U_CodeBars\"),'') as U_CodeBarsAlt, coalesce((select max(\"U_Fator\") from \"@S_CDAUT\" c where o.\"CodeBars\" = c.\"U_CodeBars\"),'0') as U_Fator, " +
                  " o.\"ItemName\", o.\"CodeBars\" , o.\"U_CDBARRACAIXA\",  "
                  + " Case When r.\"WhsCode\" = '03' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '10' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '06' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '12' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '15' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '09' then o.\"U_PickCa\" " +
                  " else o.\"U_PickRoda\" end Local, " +
                  " coalesce((SELECT \"Obs\" FROM \"V_Separacao_Itens_Novo\" s WHERE \"AbsEntry\" = "+ped.absEntry+" and s.\"ItemCode\" = o.\"ItemCode\"),'') as OBS " +
                  " FROM PKL1 p " +
                  " INNER JOIN RDR1 r ON p.\"OrderEntry\" = r.\"DocEntry\"  AND r.\"LineNum\" = p.\"OrderLine\"  " +
                  " INNER JOIN ORDR o2 ON r.\"DocEntry\" = o2.\"DocEntry\"  " +
                  " INNER JOIN OITM o ON o.\"ItemCode\"  = r.\"ItemCode\"  " +
                  " WHERE p.\"AbsEntry\" = " + ped.absEntry + "  " +
                  " and r.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\" Group by x.\"ItemCode\" having sum(\"Qtd\") >= p.\"RelQtty\") " +
                  " and r.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\"  AND \"Qtd\" = -1)" +
                  " group by p.\"AbsEntry\", o2.\"U_Num_Pedido\",o2.\"DocEntry\", o2.\"U_Viagem\", o2.\"U_PistaN\", o.\"ItemCode\",o.\"SuppCatNum\", o.\"PurFactor1\"," +
                  " o.\"ItemName\", o.\"CodeBars\" , o.\"U_CDBARRACAIXA\",  o2.\"CardCode\",\"WhsCode\",  o.\"U_BLOCO_PIC\",o.\"U_SEQUENCIA_PIC\", o.\"U_PickVe\",o.\"U_PickCa\" ,o.\"U_PickRoda\" " +
                  "  ORDER BY  r.\"WhsCode\",o.\"U_BLOCO_PIC\",o.\"U_SEQUENCIA_PIC\" ,  o.\"U_PickCa\", o.\"U_PickRoda\"  ");
                }

                while (!QryF.EoF)
                {
                    Item item = new Item();
                    item.pedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString();
                    item.AbsEntry = Convert.ToInt32(QryF.Fields.Item("AbsEntry").Value);
                    item.Qtd = Convert.ToInt32(QryF.Fields.Item("Quantity").Value);
                    qtProd += item.Qtd;
                    item.Viagem = QryF.Fields.Item("U_Viagem").Value?.ToString();
                    qtItens = Convert.ToInt32(QryF.Fields.Item("QT").Value);
                    item.PistaN = QryF.Fields.Item("U_PistaN").Value?.ToString();
                    item.Itemcode = QryF.Fields.Item("ItemCode").Value?.ToString();
                    item.MatForn = QryF.Fields.Item("SuppCatNum").Value?.ToString();
                    item.PurFactor = Convert.ToInt32(QryF.Fields.Item("PurFactor1").Value);
                    item.desc = QryF.Fields.Item("ItemName").Value?.ToString();
                    item.EAN = QryF.Fields.Item("CodeBars").Value?.ToString();
                    item.DUN = QryF.Fields.Item("U_CDBARRACAIXA").Value?.ToString();
                    
                    if (deposito.Equals("08"))
                    {
                        item.Local = Convert.ToString(QryF.Fields.Item("Mesa").Value);
                    }
                    else
                    {
                        item.Local = QryF.Fields.Item("Local").Value?.ToString();
                    }

                    item.OBS = QryF.Fields.Item("OBS").Value?.ToString();
                    item.Qtd = item.Qtd - item.QtSeparada;
                    item.deposito = QryF.Fields.Item("WhsCode").Value?.ToString();
                    item.EanAlt = QryF.Fields.Item("U_CodeBarsAlt").Value?.ToString();
                    item.PurFactorAlt = Convert.ToInt32(QryF.Fields.Item("U_Fator").Value);
                    item.QtSeparada = 0;
                    item.finalizado = "N";

                    itens.Add(item);
                    QryF.MoveNext();
                }
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }

            int deuCerto = 0;
            int cancelado = 0;
            Recordset QryConta = null;
            try
            {
                QryConta = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                QryConta.DoQuery($"SELECT count(distinct \"ItemCode\") as QT FROM LA_PKL WHERE \"AbsEntry\" = {ped.absEntry} AND \"Qtd\" >= 0");
                if (!QryConta.EoF && QryConta.Fields.Item("QT").Value != null) deuCerto = Convert.ToInt32(QryConta.Fields.Item("QT").Value);
                
                QryConta.DoQuery($"SELECT count(distinct \"ItemCode\") as QT FROM LA_PKL WHERE \"AbsEntry\" = {ped.absEntry} AND \"Qtd\" < 0");
                if (!QryConta.EoF && QryConta.Fields.Item("QT").Value != null) cancelado = Convert.ToInt32(QryConta.Fields.Item("QT").Value);
            }
            catch { }
            finally
            {
                if (QryConta != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryConta);
            }

            if (itens.Count > 0 && string.IsNullOrEmpty(ped.U_Num_Pedido))
            {
                ped.Num_Pedido = itens[0].pedido;
                ped.U_Num_Pedido = itens[0].pedido;
            }

            return new PickingResponse
            {
                Pedido = ped,
                Itens = itens,
                QtItens = qtItens,
                QtProd = qtProd,
                DeuCerto = deuCerto,
                Cancelado = cancelado
            };
        }

        public BasicResponse FinalizarItem(string userSAP, string senhaSAP, PickItemRequest request)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;
            Recordset QryF2 = null;

            try
            {
                QryF2 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                string qryFind = $"SELECT \"AbsEntry\", \"PickEntry\", \"RelQtty\" FROM PKL1 p INNER JOIN rdr1 r1 ON p.\"AbsEntry\" = r1.\"PickIdNo\" AND r1.\"LineNum\" = p.\"OrderLine\" WHERE \"AbsEntry\" = {request.AbsEntry} AND r1.\"ItemCode\" = '{request.ItemCode}'";
                QryF2.DoQuery(qryFind);

                while (!QryF2.EoF)
                {
                    QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                    
                    // Se Qtd for -1, significa que o item foi cancelado. Se não, grava a quantidade liberada (RelQtty).
                    string qtdGravar = request.Qtd == -1 ? "-1" : QryF2.Fields.Item("RelQtty").Value.ToString().Replace(",", ".");
                    
                    string qryInsert = $"Insert into LA_PKL values ({request.AbsEntry},{QryF2.Fields.Item("PickEntry").Value.ToString().Replace(",", ".")},{qtdGravar},0,null,null,null,NOW(),'{request.ItemCode}','{request.PistaN}',0,null,null,null)";
                    QryF.DoQuery(qryInsert);
                    QryF2.MoveNext();
                }

                return new BasicResponse { Success = true, Message = "Item registrado com sucesso" };
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao finalizar item: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
                if (QryF2 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF2);
            }
        }

        public BasicResponse FinalizaPedido(string userSAP, string senhaSAP, EncerrarPedidoRequest request)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                // 1. Validar se todas as linhas estão com Qtd = -1 (Cancelado)
                QryF.DoQuery($"select count(*) Linhas from RDR1 where \"DocEntry\" = {request.DocEntry}");
                int linhasRDR1 = (int)QryF.Fields.Item("Linhas").Value;

                QryF.DoQuery($"select count(*) Linhas from LA_PKL where \"AbsEntry\" = {request.AbsEntry} and \"Qtd\" = -1");
                int linhasCanceladas = (int)QryF.Fields.Item("Linhas").Value;



                QryF.DoQuery($"select \"U_VolDif\" from ordr where \"DocEntry\" = {request.DocEntry} ");
                string Permitir = (string)QryF.Fields.Item("U_VolDif").Value;


                // 2. Calcular quantidade de caixas esperadas

                string queryQt = $"SELECT sum(qtdcxINT) qtdcxINT, sum(qtdcx - x.QTDCXINT) qtdfrac from (SELECT m.\"ItemCode\", r.\"Quantity\" / m.\"PurFactor1\"  qtdcx, FLOOR(r.\"Quantity\" / m.\"PurFactor1\") qtdcxINT FROM RDR1 r inner join oitm m on r.\"ItemCode\" = m.\"ItemCode\" WHERE r.\"PickIdNo\" = {request.AbsEntry} ";
                    
                    
                    

                

                if (!string.IsNullOrEmpty(request.Deposito))
                {
                    queryQt += $" AND r.\"WhsCode\" = '{request.Deposito}'";
                }

               queryQt +=  $"and r.\"ItemCode\" not in (select x.\"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = {request.AbsEntry} and x.\"Qtd\" < 0 ) and  r.\"ItemCode\" not in ('70100','70101','70102','70106','70107','70103','70104','70105','70108','70109','70140') )x";

                QryF.DoQuery(queryQt);
                double qtcaixa = 0;
                double qtcaixaFechada = 0;



                // Prevenção caso a query retorne null na soma
                qtcaixa = Convert.ToDouble(QryF.Fields.Item("qtdfrac").Value);
                qtcaixaFechada = Convert.ToDouble(QryF.Fields.Item("qtdcxINT").Value);


                //Novo Calculo para Vassouras


                string queryQtVassoura = $"SELECT coalescE(sum(qtdcxINT) * 2,0) qtdcxINT, coalescE(sum(qtdcx - x.QTDCXINT) * 2,0) qtdfrac from (SELECT m.\"ItemCode\", r.\"Quantity\" / m.\"PurFactor1\"  qtdcx, FLOOR(r.\"Quantity\" / m.\"PurFactor1\") qtdcxINT FROM RDR1 r inner join oitm m on r.\"ItemCode\" = m.\"ItemCode\" WHERE r.\"PickIdNo\" = {request.AbsEntry} ";






                if (!string.IsNullOrEmpty(request.Deposito))
                {
                    queryQtVassoura += $" AND r.\"WhsCode\" = '{request.Deposito}'";
                }

                queryQtVassoura += $"and r.\"ItemCode\" not in (select x.\"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = {request.AbsEntry} and x.\"Qtd\" < 0 ) and  r.\"ItemCode\" in  ('70100','70101','70102','70106','70107','70103','70104','70105','70108','70109','70140') )x";

                QryF.DoQuery(queryQtVassoura);

                // Prevenção caso a query retorne null na soma
                qtcaixa = qtcaixa + Convert.ToDouble(QryF.Fields.Item("qtdfrac").Value);
                qtcaixaFechada = qtcaixaFechada + Convert.ToDouble(QryF.Fields.Item("qtdcxINT").Value);

                if (Permitir.Equals("N"))
                {
                    if (qtcaixa > 0 && request.CaixaFracionada == 0)
                    {
                        return new BasicResponse { Success = false, Message = "Obrigatório ter pelo menos uma caixa Fracionada" };
                    }
                    if (qtcaixa == 0 && request.CaixaFracionada != 0)
                    {
                        return new BasicResponse { Success = false, Message = "Não deve ter caixa Fracionada" };
                    }
                    if (Convert.ToInt32(qtcaixaFechada) != request.CaixaFechada && !request.IgnoreWarnings)
                    {
                        if (request.Deposito.Equals("03") || request.Deposito.Equals("10"))
                        {
                                return new BasicResponse { Success = false, Message = "Quantidade de Caixas Fechadas divergente da quantidade solicitada" };
                        }
                        else
                        {
                            return new BasicResponse { Success = false, Message = "CONFIRMATION_REQUIRED:Quantidade de Caixas Fechadas divergente da quantidade solicitada, deseja prosseguir ? " };
                        }
                    }
                    // 4. Divergência pede confirmação


                }
                // 3. Regras de negócio de Caixas

                // 5. Início da transação do SAP DI API
                SAPbobsCOM.PickLists pick = (SAPbobsCOM.PickLists)company.GetBusinessObject(BoObjectTypes.oPickLists);
                if (!pick.GetByKey(request.AbsEntry))
                    return new BasicResponse { Success = false, Message = "PickList não encontrado no SAP." };

                SAPbobsCOM.Documents tbPedidos = (SAPbobsCOM.Documents)company.GetBusinessObject(BoObjectTypes.oOrders);
                if (tbPedidos.GetByKey(request.DocEntry))
                {
                    tbPedidos.TaxExtension.PackQuantity += (request.CaixaFechada + request.CaixaFracionada);
                    tbPedidos.Update();
                }

                QryF.DoQuery($"Update LA_PKL Set \"Volume\" = {request.CaixaFechada}, \"VOLUMEFRAC\" = {request.CaixaFracionada} where \"AbsEntry\" = {request.AbsEntry}");

                SAPbobsCOM.PickLists_Lines lines = pick.Lines;
                for (int i = 0; i < lines.Count; i++)
                {
                    lines.SetCurrentLine(i);
                    QryF.DoQuery($"Select \"Qtd\" AS QT, coalesce(\"ItemCode\",'') as ItemCode from LA_PKL where \"AbsEntry\" = {request.AbsEntry} and \"PickEntry\" = {lines.LineNumber}");
                    
                    if (!QryF.EoF && Convert.ToDouble(QryF.Fields.Item("QT").Value) > 0)
                    {
                        lines.PickedQuantity = Convert.ToDouble(QryF.Fields.Item("QT").Value);
                    }
                    else if (!QryF.EoF)
                    {
                        // Cortou o item, precisa fechar a linha no pedido
                        SAPbobsCOM.Documents tbPedidos2 = (SAPbobsCOM.Documents)company.GetBusinessObject(BoObjectTypes.oOrders);
                        if (tbPedidos2.GetByKey(lines.OrderEntry))
                        {
                            for (int i2 = 0; i2 < tbPedidos2.Lines.Count; i2++)
                            {
                                tbPedidos2.Lines.SetCurrentLine(i2);
                                if (tbPedidos2.Lines.ItemCode == QryF.Fields.Item("ItemCode").Value.ToString())
                                {
                                    tbPedidos2.Lines.LineStatus = BoStatus.bost_Close;
                                }
                            }
                            tbPedidos2.Update();
                        }
                    }
                }

                // Remove o '/' de abandono anterior se existir, e marca como finalizado pelo usuario
                pick.Name = pick.Name;
                pick.Update();

                QryF.DoQuery($"insert into TI_PICKING_LOG values ('{request.UsuarioWindows}',NOW(),{request.CaixaFechada}, {request.CaixaFracionada},{request.AbsEntry},{request.DocEntry})");

                return new BasicResponse { Success = true, Message = "Pedido finalizado com sucesso no SAP!" };
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao encerrar pedido: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public List<Pedido> ListaRecuperaveis(string userSAP, string senhaSAP)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;
            List<Pedido> lista = new List<Pedido>();

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                // Busca os PickLists que possuem uma barra no nome (sinalizando andamento do coletor) e estao com Status 'R' (Liberado/Release)
                QryF.DoQuery("SELECT distinct r.\"DocEntry\", r.\"U_Num_Pedido\", p.\"AbsEntry\" FROM ORDR r INNER JOIN PKL1 p ON r.\"DocEntry\" = p.\"OrderEntry\" INNER JOIN OPKL o ON o.\"AbsEntry\" = p.\"AbsEntry\" WHERE o.\"Name\" LIKE '%/' AND o.\"Status\" = 'R'");

                while (!QryF.EoF)
                {
                    var pedidoObj = new Pedido
                    {
                        Num_Pedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString() ?? "",
                        U_Num_Pedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString() ?? "",
                        DocEntry = Convert.ToInt32(QryF.Fields.Item("DocEntry").Value),
                        absEntry = Convert.ToInt32(QryF.Fields.Item("AbsEntry").Value),
                        Status = "Recuperado"
                    };
                    lista.Add(pedidoObj);
                    QryF.MoveNext();
                }

                return lista;
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao listar pedidos para recuperação: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public object DiagnosticoPicklist(string userSAP, string senhaSAP, string usuarioWindows)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;
            var resultados = new System.Collections.Generic.List<object>();

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                // Busca PickLists cujo nome CONTENHA o usuario (para ver todas as variações: com /, sem /, etc)
                QryF.DoQuery($"SELECT o.\"AbsEntry\", o.\"Name\", o.\"Status\" FROM OPKL o WHERE o.\"Name\" LIKE '%{usuarioWindows}%' ORDER BY o.\"AbsEntry\" DESC");

                while (!QryF.EoF)
                {
                    resultados.Add(new
                    {
                        AbsEntry = QryF.Fields.Item("AbsEntry").Value?.ToString(),
                        Name = QryF.Fields.Item("Name").Value?.ToString(),
                        Status = QryF.Fields.Item("Status").Value?.ToString()
                    });
                    QryF.MoveNext();
                }

                return new { Picklists = resultados, Total = resultados.Count };
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public BasicResponse AbandonarPedido(string userSAP, string senhaSAP, string usuarioWindows, int absEntry)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);

            try
            {
                // Apenas altera o nome via objeto PickLists — igual ao sistema antigo.
                // NÃO fazemos UPDATE SQL direto em tabelas SAP (PKL1, OPKL etc.)
                SAPbobsCOM.PickLists pick = (SAPbobsCOM.PickLists)company.GetBusinessObject(BoObjectTypes.oPickLists);
                if (!pick.GetByKey(absEntry))
                    throw new Exception($"PickList {absEntry} não encontrado no SAP.");


                    pick.Name = pick.Name + '/';
                    int retUpdate = pick.Update();
                    if (retUpdate != 0)
                    {
                        string errMsg = company.GetLastErrorDescription();
                        throw new Exception($"Falha ao atualizar PickList no SAP: {errMsg}");
                    }
        

                return new BasicResponse { Success = true, Message = "Separação abandonada com sucesso." };
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao abandonar o pedido: {ex.Message}");
            }
        }


        public BasicResponse ReabrirPedido(string userSAP, string senhaSAP, int absEntry)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                
                // Exclui os itens cancelados (< 0) para reabrir
                QryF.DoQuery($"DELETE FROM LA_PKL WHERE \"AbsEntry\" = {absEntry} AND \"Qtd\" < 0");

                return new BasicResponse { Success = true, Message = "Pedido reaberto com sucesso." };
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao reabrir o pedido: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public PickingResponse RecuperarPedido(string userSAP, string senhaSAP, string usuarioWindows, int absEntry)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                PickingResponse response = new PickingResponse { Sucesso = true, Itens = new List<Item>() };

                // Emula a query do StartPicking, mas forcando pelo AbsEntry especifico
                QryF.DoQuery("SELECT p.\"AbsEntry\", o2.\"U_Num_Pedido\", o2.\"DocEntry\", o2.\"U_Viagem\", o2.\"U_PistaN\", o.\"ItemCode\", " +
                  " o.\"SuppCatNum\" as MatForn, sum(r.\"Quantity\") as Quantity, o.\"PurFactor1\", coalesce((select max(\"U_Fator\") from \"@S_CDAUT\" c where o.\"CodeBars\" = c.\"U_CodeBars\"),'0') as U_Fator, o.\"ItemName\", o.\"CodeBars\", " +
                  " o.\"U_CDBARRACAIXA\" as CodeBarsCx, " +
                  " coalesce((select max(\"U_CodeBars\") from \"@S_CDAUT\" c where o.\"CodeBars\" = c.\"U_CodeBars\"),'') as EanAlt, " +
                  " Case When r.\"WhsCode\" = '03' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '10' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '06' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '12' then o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\" " +
                  " when r.\"WhsCode\" = '09' then o.\"U_PickCa\" " +
                  " else o.\"U_PickRoda\" end Local, " +
                  " coalesce((select \"U_SKILL_NFSEEMAIL\" from OCRD c where c.\"CardCode\" = o2.\"CardCode\"),'') as OBS " +
                  " FROM PKL1 p " +
                  " INNER JOIN RDR1 r ON p.\"OrderEntry\" = r.\"DocEntry\"  AND r.\"LineNum\" = p.\"OrderLine\"  " +
                  " INNER JOIN ORDR o2 ON r.\"DocEntry\" = o2.\"DocEntry\"  " +
                  " INNER JOIN OITM o ON o.\"ItemCode\"  = r.\"ItemCode\"  " +
                  " WHERE p.\"AbsEntry\" = " + absEntry + "  " +
                  " and r.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\" Group by x.\"ItemCode\" having sum(\"Qtd\") >= p.\"RelQtty\") " +
                  " and r.\"ItemCode\" not in (Select \"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = p.\"AbsEntry\"  AND \"Qtd\" = -1)" +
                  " group by p.\"AbsEntry\", o2.\"U_Num_Pedido\",o2.\"DocEntry\", o2.\"U_Viagem\", o2.\"U_PistaN\", o.\"ItemCode\",o.\"SuppCatNum\", o.\"PurFactor1\"," +
                  " o.\"ItemName\", o.\"CodeBars\" , o.\"U_CDBARRACAIXA\",  o2.\"CardCode\",\"WhsCode\",  o.\"U_BLOCO_PIC\",o.\"U_SEQUENCIA_PIC\", o.\"U_PickVe\",o.\"U_PickCa\" ,o.\"U_PickRoda\" " +
                  " ORDER BY r.\"WhsCode\",o.\"U_BLOCO_PIC\",o.\"U_SEQUENCIA_PIC\" ,  o.\"U_PickCa\", o.\"U_PickRoda\" ");

                int qtProd = 0;
                while (!QryF.EoF)
                {
                    Item item = new Item
                    {
                        pedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString(),
                        AbsEntry = Convert.ToInt32(QryF.Fields.Item("AbsEntry").Value),
                        Qtd = Convert.ToInt32(QryF.Fields.Item("Quantity").Value),
                        Viagem = QryF.Fields.Item("U_Viagem").Value?.ToString(),
                        PistaN = QryF.Fields.Item("U_PistaN").Value?.ToString(),
                        Itemcode = QryF.Fields.Item("ItemCode").Value?.ToString(),
                        desc = QryF.Fields.Item("ItemName").Value?.ToString(),
                        EAN = QryF.Fields.Item("CodeBars").Value?.ToString(),
                        DUN = QryF.Fields.Item("CodeBarsCx").Value?.ToString(),
                        MatForn = QryF.Fields.Item("MatForn").Value?.ToString(),
                        Local = QryF.Fields.Item("Local").Value?.ToString(),
                        OBS = QryF.Fields.Item("OBS").Value?.ToString(),
                        EanAlt = QryF.Fields.Item("EanAlt").Value?.ToString(),
                        PurFactor = QryF.Fields.Item("PurFactor1").Value != null && QryF.Fields.Item("PurFactor1").Value.ToString() != "" ? Convert.ToInt32(QryF.Fields.Item("PurFactor1").Value) : 0,
                        PurFactorAlt = QryF.Fields.Item("U_Fator").Value != null && QryF.Fields.Item("U_Fator").Value.ToString() != "" ? Convert.ToInt32(QryF.Fields.Item("U_Fator").Value) : 0
                    };

                    qtProd += item.Qtd;
                    response.Itens.Add(item);

                    if (response.Pedido == null)
                    {
                        response.Pedido = new Pedido
                        {
                            Num_Pedido = item.pedido,
                            U_Num_Pedido = item.pedido,
                            DocEntry = Convert.ToInt32(QryF.Fields.Item("DocEntry").Value),
                            absEntry = item.AbsEntry,
                            Status = "Em Andamento",
                            NomeSeparador = usuarioWindows
                        };
                    }

                    QryF.MoveNext();
                }

                response.QtProd = qtProd;
                response.QtItens = response.Itens.Count;

                try
                {
                    QryF.DoQuery($"SELECT count(distinct \"ItemCode\") as QT FROM LA_PKL WHERE \"AbsEntry\" = {absEntry} AND \"Qtd\" >= 0");
                    if (!QryF.EoF && QryF.Fields.Item("QT").Value != null) response.DeuCerto = Convert.ToInt32(QryF.Fields.Item("QT").Value);
                    
                    QryF.DoQuery($"SELECT count(distinct \"ItemCode\") as QT FROM LA_PKL WHERE \"AbsEntry\" = {absEntry} AND \"Qtd\" < 0");
                    if (!QryF.EoF && QryF.Fields.Item("QT").Value != null) response.Cancelado = Convert.ToInt32(QryF.Fields.Item("QT").Value);
                }
                catch { }

                if (response.Itens.Count == 0)
                {
                    // Caso todos os itens ja tenham sido separados, retorna só o Pedido
                    QryF.DoQuery($"SELECT distinct o.\"U_Num_Pedido\", o.\"DocEntry\" FROM ORDR o INNER JOIN PKL1 p ON o.\"DocEntry\" = p.\"OrderEntry\" WHERE p.\"AbsEntry\" = {absEntry}");
                    if (!QryF.EoF)
                    {
                        response.Pedido = new Pedido
                        {
                            Num_Pedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString(),
                            U_Num_Pedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString(),
                            DocEntry = Convert.ToInt32(QryF.Fields.Item("DocEntry").Value),
                            absEntry = absEntry,
                            Status = "Finalizado/Pronto Para Encerramento",
                            NomeSeparador = usuarioWindows
                        };
                    }
                    else
                    {
                        response.Sucesso = false;
                        response.Mensagem = "Pedido não encontrado.";
                    }
                }

                // Ao recuperar, remove o ' /' do nome do PickList para que o pedido saia da lista de recuperáveis
                // e para que o Abandonar possa funcionar novamente caso necessário
                try
                {
                    SAPbobsCOM.PickLists pick = (SAPbobsCOM.PickLists)company.GetBusinessObject(BoObjectTypes.oPickLists);
                    if (pick.GetByKey(absEntry) && pick.Name.EndsWith("/"))
                    {
                        pick.Name = pick.Name + usuarioWindows;
                        pick.Update(); // Se falhar, ignora — o essencial é retornar os itens
                    }
                }
                catch { /* ignora erro ao limpar o nome — não deve impedir a recuperação */ }

                return response;
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao recuperar pedido: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public BasicResponse ObterStatusFinalizacao(string userSAP, string senhaSAP, int docEntry, int absEntry)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                int NSep = 0;
                int SSep = 0;

                QryF.DoQuery($"SELECT count(*) as QT FROM rdr1 r WHERE r.\"DocEntry\" = {docEntry} AND coalesce(r.\"PickIdNo\",1) NOT IN ({absEntry}) AND \"PickStatus\" IN ('N','R')");
                NSep = Convert.ToInt32(QryF.Fields.Item("QT").Value);

                QryF.DoQuery($"SELECT count(*) as QT FROM rdr1 r WHERE r.\"DocEntry\" = {docEntry} AND r.\"PickIdNo\" NOT IN ({absEntry}) AND \"PickStatus\" IN ('Y')");
                SSep = Convert.ToInt32(QryF.Fields.Item("QT").Value);

                string status = "";
                if (NSep > 0 && SSep > 0)
                {
                    status = "Junta e Continua";
                }
                else if (NSep > 0 && SSep == 0)
                {
                    status = "Continua";
                }
                else if (NSep == 0 && SSep > 0)
                {
                    status = "Junta";
                }

                return new BasicResponse { Success = true, Message = status };
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao verificar status de finalização: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public int GetCaixasEsperadas(string userSAP, string senhaSAP, int absEntry)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                // Verifica se U_VolDif da ORDR é diferente de S
                QryF.DoQuery($"SELECT DISTINCT o.\"U_VolDif\" FROM ordr o INNER JOIN RDR1 r ON o.\"DocEntry\" = r.\"DocEntry\" WHERE r.\"PickIdNo\" = {absEntry}");
                if (QryF.RecordCount > 0)
                {
                    string uVolDif = Convert.ToString(QryF.Fields.Item("U_VolDif").Value) ?? "";
                    if (uVolDif.Equals("S", StringComparison.OrdinalIgnoreCase))
                    {
                        return -1;
                    }
                }

                // Utiliza a exata mesma query do Form1.cs do sistema antigo
                QryF.DoQuery($"SELECT sum(QTD) QTD from (SELECT m.\"ItemCode\", FLOOR(sum(r.\"Quantity\") / m.\"PurFactor1\") as QTD FROM RDR1 r inner join oitm m on r.\"ItemCode\" = m.\"ItemCode\" WHERE r.\"PickIdNo\" = {absEntry} and r.\"ItemCode\" not in (select x.\"ItemCode\" from LA_PKL x where x.\"AbsEntry\" = {absEntry} and x.\"Qtd\" < 0 ) GROUP BY m.\"PurFactor1\" , m.\"ItemCode\")x");
                
                int qtcaixa = Convert.ToInt32(QryF.Fields.Item("QTD").Value);
                
                return qtcaixa;
            }
            catch (Exception ex)
            {
                throw new Exception($"Erro ao calcular caixas esperadas: {ex.Message}");
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }

        public DadosEncerramentoResponse ObterDadosEncerramento(string userSAP, string senhaSAP, int absEntry, int docEntry = 0)
        {
            Company company = _connectionManager.GetConnection(userSAP, senhaSAP);
            Recordset QryF = null;

            try
            {
                QryF = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                string whereClause = absEntry > 0 
                    ? $"p.\"AbsEntry\" = {absEntry}" 
                    : $"o.\"DocEntry\" = {docEntry}";

                string query = $@"
                    SELECT DISTINCT 
                        o.""U_Num_Pedido"", 
                        coalesce(o.""U_PistaN"", (SELECT max(""PistaN"") FROM LA_PKL WHERE ""AbsEntry"" = p.""AbsEntry""), '0') AS ""Pista"",
                        (SELECT count(distinct ""ItemCode"") FROM LA_PKL WHERE ""AbsEntry"" = p.""AbsEntry"" AND ""Qtd"" >= 0) AS ""DeuCerto"",
                        (SELECT count(distinct ""ItemCode"") FROM LA_PKL WHERE ""AbsEntry"" = p.""AbsEntry"" AND ""Qtd"" < 0) AS ""Cancelado""
                    FROM PKL1 p
                    INNER JOIN ORDR o ON o.""DocEntry"" = p.""OrderEntry""
                    WHERE {whereClause}";

                QryF.DoQuery(query);

                if (!QryF.EoF)
                {
                    string numPedido = QryF.Fields.Item("U_Num_Pedido").Value?.ToString() ?? "";
                    string pista = QryF.Fields.Item("Pista").Value?.ToString() ?? "0";
                    int deuCerto = Convert.ToInt32(QryF.Fields.Item("DeuCerto").Value ?? 0);
                    int cancelado = Convert.ToInt32(QryF.Fields.Item("Cancelado").Value ?? 0);

                    return new DadosEncerramentoResponse
                    {
                        Sucesso = true,
                        NumPedido = numPedido,
                        Pista = pista,
                        QtdSeparada = deuCerto,
                        QtdCancelada = cancelado
                    };
                }

                return new DadosEncerramentoResponse
                {
                    Sucesso = false,
                    Mensagem = "Dados do pedido não encontrados."
                };
            }
            catch (Exception ex)
            {
                return new DadosEncerramentoResponse
                {
                    Sucesso = false,
                    Mensagem = $"Erro ao obter dados de encerramento: {ex.Message}"
                };
            }
            finally
            {
                if (QryF != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(QryF);
            }
        }
    }
}

