using System.Collections.Generic;

namespace TI_Picking.API.Models
{
    public class PickingResponse
    {
        public Pedido Pedido { get; set; }
        public List<Item> Itens { get; set; }
        public string Status { get; set; }
        public int DeuCerto { get; set; }
        public int Cancelado { get; set; }
        public double QtItens { get; set; }
        public double QtProd { get; set; }
        public bool Sucesso { get; set; } = true;
        public string Mensagem { get; set; }
    }

    public class BasicResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; }
    }

    public class DadosEncerramentoResponse
    {
        public bool Sucesso { get; set; } = true;
        public string Mensagem { get; set; }
        public string NumPedido { get; set; }
        public string Pista { get; set; }
        public int QtdSeparada { get; set; }
        public int QtdCancelada { get; set; }
    }
}

