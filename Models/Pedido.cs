using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace TI_Picking.API.Models
{
    public class Pedido
    {
        public int DocEntry { get; set; }
        public String Num_Pedido { get; set; }
        public String U_Num_Pedido { get; set; }
        public String Status { get; set; }
        public int absEntry { get; set; }
        public string NomeSeparador { get; set; }
    }
}
