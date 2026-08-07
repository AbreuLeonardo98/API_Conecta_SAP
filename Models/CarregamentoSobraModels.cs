using System;

namespace TI_Picking.API.Models
{
    public class CarregamentoSobraValidarRequest
    {
        public string UsuarioWindows { get; set; }
        public string Barcode { get; set; }
    }

    public class CarregamentoSobraValidarResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; }
        public string Pedido { get; set; }
        public string Pista { get; set; }
        public string Volume { get; set; }
        public string Viagem { get; set; }
    }
}
