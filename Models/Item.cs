using System;

namespace TI_Picking.API.Models
{
    public class Item
    {
        public int AbsEntry { get; set; }
        public int PickEntry { get; set; }
        public int Qtd { get; set; }
        public int Volume { get; set; }
        public DateTime data { get; set; }
        public String Itemcode { get; set; }
        public String PistaN { get; set; }
        public int VolumeFrac { get; set; }
        public String pedido { get; set; }
        public int QtItens { get; set; }
        public String Viagem { get; set; }
        public String MatForn { get; set; }
        public String Local { get; set; }
        public String desc { get; set; }
        public String EAN { get; set; }
        public String DUN { get; set; }

        public String EanAlt { get; set; }
        public int PurFactor { get; set; }

        public int PurFactorAlt { get; set; }

        public String OBS { get; set; }
        public int QtSeparada { get; set; }

        public String deposito { get; set; }

        public String finalizado { get; set; }


    }
}
