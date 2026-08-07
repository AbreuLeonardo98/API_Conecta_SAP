using SAPbobsCOM;
using System;
using TI_Picking.API.Models;

namespace TI_Picking.API.Services
{
    public class CarregamentoService
    {
        private readonly SapConnectionManager _connectionManager;
        private readonly SapService _sapService;

        public CarregamentoService(SapConnectionManager connectionManager, SapService sapService)
        {
            _connectionManager = connectionManager;
            _sapService = sapService;
        }

        public CarregamentoViagemResponse BuscarViagem(string usuarioWindows, int viagem)
        {
            var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
            Company company = _connectionManager.GetConnection(userSap, senhaSap);
            Recordset Qry = null;
            Recordset Qry2 = null;
            Recordset Qry3 = null;

            try
            {
                Qry = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                Qry2 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                Qry3 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                string tSQL = $@" select top 1 v.""DocEntry"",""DocNum"", ""U_Num_Pedido"" PEDIDO, max(""Volume"") as ""Volume"", ""CityS"", ""U_Pista"" PISTA, ""U_MsgNF"" MSG, cast(""Peso"" as numeric(10,2)) Peso 
                                 from V_CARREGAMENTO V ";

                if (viagem == 4 || viagem == 5 || viagem == 6)
                {
                    tSQL += @" INNER JOIN ""@TBCIDADE"" t ON T.""U_Cidade"" = v.""CityS"" ";
                }

                tSQL += $@" where ""U_Viagem"" = '{viagem}' 
                            and (""Usuario"" = '{usuarioWindows}' or ""Usuario"" = '') ";

                if (viagem == 30 || viagem == 31 || viagem == 32 || viagem == 33 || viagem == 34 || viagem == 35 || viagem == 36 || viagem == 37 || viagem == 38 || viagem == 39 || viagem == 47 || viagem == 49 || viagem == 50 || viagem == 51 || viagem == 52 || viagem == 53 || viagem == 54 || viagem == 55 || viagem == 56 || viagem == 57 || viagem == 58 || viagem == 59 || viagem == 9 || viagem == 46 || viagem == 45)
                {
                    tSQL += @" group by v.""DocEntry"", ""DocNum"", ""U_Num_Pedido"",""CityS"", ""U_Pista"", ""U_MsgNF"", ""Peso"", v.""U_SeqCarregamento"", v.""U_SEQ_VIAGEM"", ""U_HoraCarr"" 
                               order by coalesce(v.""U_SeqCarregamento"", 99999),v.""U_SEQ_VIAGEM"", ""U_HoraCarr"", ""Volume"" ";
                }
                else if (viagem == 4 || viagem == 5 || viagem == 6)
                {
                    tSQL += @" group by v.""DocEntry"", ""DocNum"", ""U_Num_Pedido"",""CityS"", ""U_Pista"", ""U_MsgNF"", ""Peso"", v.""U_SeqCarregamento"", v.""U_SEQ_VIAGEM"", ""U_HoraCarr"",t.""U_Sequencia"" 
                               order by coalesce(t.""U_Sequencia"",0),coalesce(v.""U_SeqCarregamento"",99999),v.""U_SEQ_VIAGEM"", ""U_HoraCarr"", ""Volume"" ";
                }
                else
                {
                    tSQL += @" group by v.""DocEntry"", ""DocNum"", ""U_Num_Pedido"",""CityS"", ""U_Pista"", ""U_MsgNF"", ""Peso"", v.""U_SeqCarregamento"", v.""U_SEQ_VIAGEM"", ""U_HoraCarr"" 
                               order by coalesce(v.""U_SeqCarregamento"",99999),v.""U_SEQ_VIAGEM"", ""U_HoraCarr"", ""Volume"" ";
                }

                Qry.DoQuery(tSQL);

                if (Qry.EoF)
                {
                    return new CarregamentoViagemResponse { Sucesso = false, Mensagem = "Nenhum Pedido encontrado" };
                }

                string docEntry = Qry.Fields.Item("DocEntry").Value.ToString();

                tSQL = $@" insert into CARREGAMENTO_USUARIO Values ('{docEntry}' ,'{usuarioWindows}' ,now()) ";
                Qry2.DoQuery(tSQL);

                tSQL = $@" select sum(""Volume"") Volume from V_CARREGAMENTO V ";
                if (viagem == 4 || viagem == 5 || viagem == 6)
                {
                    tSQL += @" INNER JOIN ""@TBCIDADE"" t ON T.""U_Cidade"" = v.""CityS"" ";
                }
                tSQL += $@" where ""U_Viagem"" = '{viagem}' ";

                Qry3.DoQuery(tSQL);

                double volumeTotalViagem = 0;
                if (!Qry3.EoF)
                {
                    volumeTotalViagem = Convert.ToDouble(Qry3.Fields.Item("Volume").Value);
                }

                string labelCidade = "Outros";
                switch (viagem)
                {
                    case 30: labelCidade = "Guarulhos"; break;
                    case 31: labelCidade = "Cajamar"; break;
                    case 32: labelCidade = "Sumaré"; break;
                    case 33: labelCidade = "Ribeirão Preto"; break;
                    case 34: labelCidade = "Marilia"; break;
                    case 35: labelCidade = "S.J Rio Preto"; break;
                    case 36: labelCidade = "Embu"; break;
                    case 37: labelCidade = "Pindamonhangaba"; break;
                    case 38: labelCidade = "Regente Feijó"; break;
                    case 39: labelCidade = "ABC"; break;
                    case 47: labelCidade = "Franca"; break;
                    case 49: labelCidade = "Barbosa"; break;
                    case 50: labelCidade = "Registro"; break;
                    case 51: labelCidade = "P. Grande"; break;
                    case 52: labelCidade = "Mogi"; break;
                    case 53: labelCidade = "Araçatuba"; break;
                    case 54: labelCidade = "Fernandópolis"; break;
                    case 55: labelCidade = "Sorocaba"; break;
                    case 56: labelCidade = "Bauru"; break;
                    case 57: labelCidade = "Itapeva"; break;
                    case 58: labelCidade = "Pirassununga"; break;
                    case 59: labelCidade = "Atibaia"; break;
                    case 9: labelCidade = "Itapetininga"; break;
                    case 46: labelCidade = "Lapa"; break;
                    case 45: labelCidade = "Caraguatatuba"; break;
                }

                return new CarregamentoViagemResponse
                {
                    Sucesso = true,
                    DocEntry = docEntry,
                    DocNum = Qry.Fields.Item("DocNum").Value.ToString(),
                    Pedido = Qry.Fields.Item("PEDIDO").Value.ToString(),
                    Volume = Convert.ToDouble(Qry.Fields.Item("Volume").Value),
                    VolumeTotalViagem = volumeTotalViagem,
                    CityS = Qry.Fields.Item("CityS").Value.ToString(),
                    Pista = Qry.Fields.Item("PISTA").Value.ToString(),
                    MsgNf = Qry.Fields.Item("MSG").Value.ToString(),
                    Peso = Convert.ToDouble(Qry.Fields.Item("Peso").Value),
                    LabelCidade = labelCidade
                };
            }
            catch (Exception ex)
            {
                return new CarregamentoViagemResponse { Sucesso = false, Mensagem = ex.Message };
            }
            finally
            {
                if (Qry != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry);
                if (Qry2 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry2);
                if (Qry3 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry3);
            }
        }

        public BasicResponse ValidarEAtualizar(string usuarioWindows, int viagem, string pedidoBarcode, string numPedido, double volumeInformado)
        {
            var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
            Company company = _connectionManager.GetConnection(userSap, senhaSap);
            Recordset Qry = null;
            Recordset Qry2 = null;

            try
            {
                Qry = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);
                Qry2 = (Recordset)company.GetBusinessObject(BoObjectTypes.BoRecordset);

                string docEntryExtraido = "";
                if (pedidoBarcode.Length == 12)
                {
                    docEntryExtraido = pedidoBarcode.Substring(5, 6);
                }
                else if (pedidoBarcode.Length == 13)
                {
                    docEntryExtraido = pedidoBarcode.Substring(6, 6);
                }
                else
                {
                    return new BasicResponse { Success = false, Message = "Código de barras não confere" };
                }

                string tSQL = $@" select ""DocEntry"", ""U_Num_Pedido"" PEDIDO, ""Volume"", ""CityS"", ""U_Pista"" PISTA, ""U_MsgNF"" MSG, cast(""Peso"" as numeric(10,2)) Peso, ""U_SeqCarregamento""  
                                 from V_CARREGAMENTO 
                                 where ""U_Num_Pedido"" = '{numPedido}' 
                                 order by ""U_SeqCarregamento"", U_SEQ_VIAGEM, ""Volume"" ";
                
                Qry.DoQuery(tSQL);

                if (Qry.EoF)
                {
                    return new BasicResponse { Success = false, Message = "Pedido não encontrado em V_CARREGAMENTO" };
                }

                string currentDocEntry = Qry.Fields.Item("DocEntry").Value.ToString();
                
                if (currentDocEntry != docEntryExtraido)
                {
                    tSQL = $@" select ""DocEntry"", ""U_Num_Pedido"" PEDIDO, ""Volume"", ""CityS"", ""U_Pista"" PISTA, ""U_MsgNF"" MSG, cast(""Peso"" as numeric(10,2)) Peso, ""U_SeqCarregamento""  
                               from V_CARREGAMENTO 
                               where ""DocEntry"" = '{docEntryExtraido}' 
                               and ""U_Viagem"" = '{viagem}' 
                               and (""Usuario"" = '{usuarioWindows}' or ""Usuario"" = '') 
                               order by ""U_SeqCarregamento"", U_SEQ_VIAGEM, ""Volume"" ";

                    Qry2.DoQuery(tSQL);

                    if (Qry2.EoF)
                    {
                        return new BasicResponse { Success = false, Message = "Não Confere" };
                    }
                    
                    tSQL = $@" DELETE FROM CARREGAMENTO_USUARIO where ""DocEntry"" = '{currentDocEntry}' and ""Usuario"" = '{usuarioWindows}' ";
                    Qry.DoQuery(tSQL);

                    tSQL = $@" insert into CARREGAMENTO_USUARIO Values ('{Qry2.Fields.Item("DocEntry").Value.ToString()}' ,'{usuarioWindows}' ,now()) ";
                    Qry.DoQuery(tSQL);
                    
                    currentDocEntry = Qry2.Fields.Item("DocEntry").Value.ToString();
                    double volumeReal = Convert.ToDouble(Qry2.Fields.Item("Volume").Value);
                    
                    if (volumeInformado != volumeReal)
                    {
                        return new BasicResponse { Success = false, Message = "Volume informado divergente" };
                    }
                }
                else
                {
                    double volumeReal = Convert.ToDouble(Qry.Fields.Item("Volume").Value);
                    if (volumeInformado != volumeReal)
                    {
                        return new BasicResponse { Success = false, Message = "Volume informado divergente" };
                    }
                }

                SAPbobsCOM.Documents ORDR = (SAPbobsCOM.Documents)company.GetBusinessObject(BoObjectTypes.oOrders);
                if (ORDR.GetByKey(Convert.ToInt32(currentDocEntry)))
                {
                    string data = DateTime.Now.ToString("HH:mm");
                    ORDR.UserFields.Fields.Item("U_CARREGADO").Value = "S";
                    ORDR.UserFields.Fields.Item("U_HoraCarr").Value = data;
                    ORDR.UserFields.Fields.Item("U_VoltaCarregamento").Value = "N";

                    if (ORDR.Update() != 0)
                    {
                        return new BasicResponse { Success = false, Message = company.GetLastErrorDescription() };
                    }
                }

                return new BasicResponse { Success = true, Message = "Carregamento atualizado com sucesso" };
            }
            catch (Exception ex)
            {
                return new BasicResponse { Success = false, Message = $"Erro ao validar: {ex.Message}" };
            }
            finally
            {
                if (Qry != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry);
                if (Qry2 != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(Qry2);
            }
        }
    }
}
