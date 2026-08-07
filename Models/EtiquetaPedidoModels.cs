namespace TI_Picking.API.Models
{
    public class EtiquetaPedidoRequest
    {
        public string? UsuarioWindows { get; set; }
        public string? Barcode { get; set; }
    }

    public class EtiquetaPedidoResponse
    {
        public bool Sucesso { get; set; }
        public string? Mensagem { get; set; }
        public string? NumPedido { get; set; }
        public string? DocEntry { get; set; }
    }
}
