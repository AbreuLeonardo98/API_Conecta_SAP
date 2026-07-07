namespace TI_Picking.API.Models
{
    public class PickItemRequest
    {
        public string? UsuarioWindows { get; set; }
        public int AbsEntry { get; set; }
        public string? ItemCode { get; set; }
        public string? PistaN { get; set; }
        public int Qtd { get; set; }
    }

    public class EncerrarPedidoRequest
    {
        public string? UsuarioWindows { get; set; }
        public int AbsEntry { get; set; }
        public int DocEntry { get; set; }
        public int CaixaFechada { get; set; }
        public int CaixaFracionada { get; set; }
        public bool IgnoreWarnings { get; set; }
        public string? Deposito { get; set; }
    }
}
