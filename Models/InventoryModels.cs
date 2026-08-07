using System.Collections.Generic;

namespace TI_Picking.API.Models
{
    public class InventoryLoginRequest
    {
        public string UsuarioWindows { get; set; } = string.Empty;
    }

    public class InventorySession
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string Type { get; set; } = string.Empty;
        public string Date { get; set; } = string.Empty;
        public string Status { get; set; } = string.Empty;
    }

    public class InventoryResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; } = string.Empty;
        public InventorySession? Session { get; set; }
    }

    public class InventoryHeader
    {
        public string Code { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string Type { get; set; } = string.Empty; // 'R' = Rotativo, 'G' = Geral
        public string DisplayText => $"{Type} {Code} - {Name}";
    }

    public class InventoryListResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; } = string.Empty;
        public List<InventoryHeader> Inventories { get; set; } = new();
    }

    public class SelectInventoryRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty; // "A", "B", "C"
    }

    public class WarehouseAddress
    {
        public string WhsCode { get; set; } = string.Empty;
        public string WhsName { get; set; } = string.Empty;
        public string DisplayName { get; set; } = string.Empty;
    }

    public class WarehouseListResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; } = string.Empty;
        public List<WarehouseAddress> Enderecos { get; set; } = new();
    }

    public class ValidateAddressRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty;
        public string Barcode { get; set; } = string.Empty;
    }

    public class ValidateAddressResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; } = string.Empty;
        public string WhsCode { get; set; } = string.Empty;
        public string WhsName { get; set; } = string.Empty;
        public string FormattedWhsName { get; set; } = string.Empty;
        public bool RequiresExpiration { get; set; }
    }

    public class ValidateItemRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty;
        public string WhsCode { get; set; } = string.Empty;
        public string Barcode { get; set; } = string.Empty;
    }

    public class ValidateItemResponse
    {
        public bool Success { get; set; }
        public string Message { get; set; } = string.Empty;
        public string ItemCode { get; set; } = string.Empty;
        public string SuppCatNum { get; set; } = string.Empty;
        public string ItemName { get; set; } = string.Empty;
        public double PurFactor { get; set; } = 1;
        public string LabelQtd { get; set; } = "Qtd CX";
        public string PickingBloco { get; set; } = string.Empty;
        public string Counted { get; set; } = "0";
        public bool RequiresExpiration { get; set; }
    }

    public class NextItemRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty;
        public string WhsCode { get; set; } = string.Empty;
        public string CurrentItem { get; set; } = string.Empty;
        public string Direction { get; set; } = "R"; // "L" (Anterior) or "R" (Próximo)
    }

    public class InformaQtdRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty;
        public string WhsCode { get; set; } = string.Empty;
        public string ItemCode { get; set; } = string.Empty;
        public string Barcode { get; set; } = string.Empty;
        public double Qtd { get; set; }
        public double PurFactor { get; set; } = 1;
        public string? DueDate { get; set; } // Formato dd/MM/yyyy
        public bool Overwrite { get; set; } = false;
    }

    public class MudarEnderecoRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty;
        public string WhsCode { get; set; } = string.Empty;
    }

    public class ZerarItemRequest
    {
        public int InvCode { get; set; }
        public string Team { get; set; } = string.Empty;
        public string WhsCode { get; set; } = string.Empty;
        public string ItemCode { get; set; } = string.Empty;
    }
}
