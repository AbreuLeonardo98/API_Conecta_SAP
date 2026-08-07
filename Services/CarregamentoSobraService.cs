using SAPbobsCOM;
using System;
using TI_Picking.API.Models;

namespace TI_Picking.API.Services
{
    public class CarregamentoSobraService
    {
        private readonly SapConnectionManager _connectionManager;
        private readonly SapService _sapService;

        public CarregamentoSobraService(SapConnectionManager connectionManager, SapService sapService)
        {
            _connectionManager = connectionManager;
            _sapService = sapService;
        }

        public CarregamentoSobraValidarResponse Validar(string usuarioWindows, string barcode)
        {
            if (string.IsNullOrWhiteSpace(barcode))
                return new CarregamentoSobraValidarResponse { Success = false, Message = "Código de barras inválido." };

            string docEntry = "";
            if (barcode.Length >= 12)
            {
                docEntry = barcode.Substring(5, 6);
            }
            else
            {
                return new CarregamentoSobraValidarResponse { Success = false, Message = "Não Confere" };
            }

            var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
            Company company = _connectionManager.GetConnection(userSap, senhaSap);

            Recordset Qry = null;
            Recordset Qry2 = null;

            try
            {
                Qry = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                Qry2 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                string tSQL = $@" select r.""DocEntry"",r.""U_PistaN"" Pista, r.""U_Num_Pedido"" Pedido,r.""U_Viagem"" Viagem,r12.""QoP"" Volume,""U_Num_Ped_Palm"",""CANCELED"" 
                                  From ORDR R 
                                  inner join RDR12 R12 on r.""DocEntry"" = r12.""DocEntry"" 
                                  WHERE R.""DocEntry"" = '{docEntry}' ";

                Qry.DoQuery(tSQL);

                if (Qry.EoF || Qry.Fields.Item("DocEntry").Value.ToString() != docEntry)
                {
                    return new CarregamentoSobraValidarResponse { Success = false, Message = "Pedido não Encontrado" };
                }

                if (Qry.Fields.Item("CANCELED").Value.ToString() == "Y")
                {
                    return new CarregamentoSobraValidarResponse { Success = false, Message = "Pedido Cancelado" };
                }

                string pedPalm = Qry.Fields.Item("U_Num_Ped_Palm").Value.ToString();

                tSQL = $@" SELECT SUM(X.QTD) QTD 
                           FROM ( 
                           select count(*) qtd 
                           from OINV NF 
                           INNER JOIN ""@LA_ROMAN"" R ON R.""U_Serial"" = NF.""Serial"" 
                           where nf.""CANCELED"" = 'N' 
                           and nf.""DocDate"" > ADD_DAYS(NOW(),-40)  
                           AND NF.""U_Num_Ped_Palm"" = '{pedPalm}' 
                           and R.""U_Situacao"" = 'AB' 
                           union all 
                           select count(*) qtd 
                           from ODLN NF 
                           INNER JOIN ""@LA_ROMAN"" R ON R.""U_Serial"" = NF.""Serial"" 
                           where nf.""CANCELED"" = 'N' 
                           and nf.""DocDate"" > ADD_DAYS(NOW(),-40)  
                           AND NF.""U_Num_Ped_Palm"" = '{pedPalm}' 
                           and R.""U_Situacao"" = 'AB' 
                           ) X ";

                Qry2.DoQuery(tSQL);

                string alertMessage = "";
                if (!Qry2.EoF && Convert.ToInt32(Qry2.Fields.Item("QTD").Value) >= 1)
                {
                    alertMessage = "Pedido em Romaneio, verifique com a Logistica (CARREGAR)";
                }

                string pedido = Qry.Fields.Item("Pedido").Value.ToString();
                string pista = Qry.Fields.Item("Pista").Value.ToString();
                string volume = Qry.Fields.Item("Volume").Value.ToString();
                string viagem = Qry.Fields.Item("Viagem").Value.ToString();

                SAPbobsCOM.Documents ORDR = (SAPbobsCOM.Documents)company.GetBusinessObject(BoObjectTypes.oOrders);
                if (ORDR.GetByKey(Convert.ToInt32(docEntry)))
                {
                    ORDR.UserFields.Fields.Item("U_CARREGADO").Value = "N";
                    ORDR.UserFields.Fields.Item("U_PistaConf").Value = "S";

                    if (ORDR.Update() != 0)
                    {
                        return new CarregamentoSobraValidarResponse { Success = false, Message = company.GetLastErrorDescription() };
                    }
                }
                else
                {
                    return new CarregamentoSobraValidarResponse { Success = false, Message = "Erro ao recuperar pedido no SAP para atualização." };
                }

                return new CarregamentoSobraValidarResponse
                {
                    Success = true,
                    Message = alertMessage != "" ? alertMessage : "Pedido Registrado",
                    Pedido = pedido,
                    Pista = pista,
                    Volume = volume,
                    Viagem = viagem
                };
            }
            catch (Exception ex)
            {
                return new CarregamentoSobraValidarResponse { Success = false, Message = $"Erro: {ex.Message}" };
            }
            finally
            {
                if (Qry != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry);
                if (Qry2 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry2);
            }
        }
    }
}
