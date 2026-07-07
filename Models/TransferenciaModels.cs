using System;
using System.Collections.Generic;

namespace TI_Picking.API.Models
{
    public class Transfer
    {
        public string COD { get; set; }
        public string Item { get; set; }
        public string CODFOR { get; set; }
        public double QTD { get; set; }
        public string EST { get; set; }
        public string caixa { get; set; }
        public string CodeBars { get; set; }
    }

    public class EstoqueCompleta
    {
        public string COD { get; set; }
        public string ItemName { get; set; }
        public double Reabastece { get; set; }
        public string WhsCode { get; set; }
        public string caixa { get; set; }
        public string CodeBars { get; set; }
    }

    public class EstoqueDistribui
    {
        public string COD { get; set; }
        public string ItemName { get; set; }
        public string CodFor { get; set; }
        public double QTD { get; set; }
        public string WhsCode { get; set; }
        public string caixa { get; set; }
        public string CodeBars { get; set; }

        public double QtCaixa { get; set; }
    }

    public class DadosProduto
    {
        public string ItemCode { get; set; }
        public string ItemName { get; set; }
        public string SuppCatNum { get; set; }
        public string Picking { get; set; }
    }


    public class DadosEstoque
    {
        public string WhsCode { get; set; }
        public string Nome { get; set; }
        public string Codigo { get; set; }
    }

    public class EstoqueOrigem
    {
        public string EST { get; set; }
        public string WhsName { get; set; }
        public double QTD { get; set; }
        public string Validade { get; set; }
        public string codeBrs { get; set; }
    }

    public class EstoqueDestino
    {
        public string EST { get; set; }
        public string Descricao { get; set; }
        public double QTD { get; set; }
    }

    public class TransferenciaEstoque
    {
        public string Material { get; set; }
        public string Origem { get; set; }
        public string Destino { get; set; }
        public int QTD { get; set; }
        public DateTime? Vecto { get; set; }
    }

    public class ConfirmarTransferenciaRequest
    {
        public string UsuarioWindows { get; set; }
        public List<TransferenciaEstoque> Transferencias { get; set; }
        public bool AtualizarVencimento { get; set; }
    }
}
