using SAPbobsCOM;
using System;
using TI_Picking.API.Models;

namespace TI_Picking.API.Services
{
    public class EtiquetaPedidoService
    {
        private readonly SapConnectionManager _connectionManager;
        private readonly SapService _sapService;

        public EtiquetaPedidoService(SapConnectionManager connectionManager, SapService sapService)
        {
            _connectionManager = connectionManager;
            _sapService = sapService;
        }

        public EtiquetaPedidoResponse RegistrarEtiqueta(string usuarioWindows, string barcode)
        {
            if (string.IsNullOrWhiteSpace(barcode))
            {
                return new EtiquetaPedidoResponse
                {
                    Sucesso = false,
                    Mensagem = "Código de barras inválido."
                };
            }

            string barcodeClean = barcode.Trim();
            string docEntry = "";

            if (barcodeClean.Length == 12)
            {
                docEntry = barcodeClean.Substring(5, 6);
            }
            else if (barcodeClean.Length == 13)
            {
                docEntry = barcodeClean.Substring(6, 6);
            }
            else
            {
                return new EtiquetaPedidoResponse
                {
                    Sucesso = false,
                    Mensagem = "Não Confere"
                };
            }

            var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
            Company company = _connectionManager.GetConnection(userSap, senhaSap);

            Recordset qry = null;
            Recordset qry2 = null;
            Recordset qry3 = null;

            try
            {
                qry = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                qry2 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                qry3 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                // 1. Verifica se já está registrado
                string tSQL = $@" select DOCENTRY, NUM_PEDIDO, USUARIO 
                                 from Registra_Etiqueta 
                                 where DOCENTRY = '{docEntry}' ";

                qry.DoQuery(tSQL);

                if (qry.RecordCount > 0)
                {
                    return new EtiquetaPedidoResponse
                    {
                        Sucesso = false,
                        Mensagem = "Pedido Já Registrado",
                        DocEntry = docEntry
                    };
                }

                // 2. Consulta no SAP (ORDR)
                tSQL = $@" select ""DocEntry"", ""U_Num_Pedido"" PEDIDO 
                           from ordr 
                           where ""DocEntry"" = '{docEntry}' ";

                qry2.DoQuery(tSQL);

                if (qry2.EoF)
                {
                    return new EtiquetaPedidoResponse
                    {
                        Sucesso = false,
                        Mensagem = "Não Confere",
                        DocEntry = docEntry
                    };
                }

                string numPedido = qry2.Fields.Item("PEDIDO").Value.ToString();

                // 3. Insere registro na tabela Registra_Etiqueta
                tSQL = $@" Insert into Registra_Etiqueta Values ('{docEntry}', '{numPedido}', '{usuarioWindows}', CURRENT_TIMESTAMP) ";
                qry3.DoQuery(tSQL);

                return new EtiquetaPedidoResponse
                {
                    Sucesso = true,
                    Mensagem = $"O Pedido {numPedido} Foi Registrado no Usuario {usuarioWindows}",
                    NumPedido = numPedido,
                    DocEntry = docEntry
                };
            }
            finally
            {
                if (qry != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(qry);
                if (qry2 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(qry2);
                if (qry3 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(qry3);
            }
        }
    }
}
