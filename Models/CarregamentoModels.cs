using System;
using System.Collections.Generic;

namespace TI_Picking.API.Models
{
    public class CarregamentoViagemRequest
    {
        public string UsuarioWindows { get; set; }
        public int Viagem { get; set; }
    }

    public class CarregamentoViagemResponse
    {
        public bool Sucesso { get; set; }
        public string Mensagem { get; set; }
        public string DocEntry { get; set; }
        public string DocNum { get; set; }
        public string Pedido { get; set; }
        public double Volume { get; set; }
        public double VolumeTotalViagem { get; set; }
        public string CityS { get; set; }
        public string Pista { get; set; }
        public string MsgNf { get; set; }
        public double Peso { get; set; }
        public string LabelCidade { get; set; }
    }

    public class CarregamentoValidarRequest
    {
        public string UsuarioWindows { get; set; }
        public int Viagem { get; set; }
        public string Pedido { get; set; }
        public string Barcode { get; set; }
        public double VolumeInformado { get; set; }
    }
}
