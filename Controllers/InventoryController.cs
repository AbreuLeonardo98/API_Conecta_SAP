using Microsoft.AspNetCore.Mvc;
using System;
using TI_Picking.API.Models;
using TI_Picking.API.Services;

namespace TI_Picking.API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class InventoryController : ControllerBase
    {
        private readonly InventoryService _inventoryService;

        public InventoryController(InventoryService inventoryService)
        {
            _inventoryService = inventoryService;
        }

        [HttpPost("login")]
        public IActionResult Login([FromBody] InventoryLoginRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                {
                    return Ok(new BasicResponse { Success = false, Message = "Usuário Windows não pode ser vazio." });
                }

                var response = _inventoryService.ValidateUser(request.UsuarioWindows);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return Ok(new BasicResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpGet("active")]
        public IActionResult GetActiveSession([FromQuery] string usuarioWindows)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(usuarioWindows))
                {
                    return Ok(new InventoryResponse { Success = false, Message = "Usuário Windows inválido." });
                }

                var response = _inventoryService.GetOrCreateActiveSession(usuarioWindows);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return Ok(new InventoryResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpGet("inventarios")]
        public IActionResult GetActiveInventories()
        {
            try
            {
                var result = _inventoryService.GetActiveInventories();
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new InventoryListResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpPost("select")]
        public IActionResult SelectInventoryAndTeam([FromBody] SelectInventoryRequest request)
        {
            try
            {
                if (request.InvCode <= 0 || string.IsNullOrWhiteSpace(request.Team))
                {
                    return Ok(new BasicResponse { Success = false, Message = "Código do inventário e equipe são obrigatórios." });
                }

                var result = _inventoryService.SelectInventoryAndTeam(request.InvCode, request.Team.Trim().ToUpper());
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new BasicResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpGet("enderecos")]
        public IActionResult GetEnderecos([FromQuery] int invCode, [FromQuery] string team)
        {
            try
            {
                if (invCode <= 0 || string.IsNullOrWhiteSpace(team))
                {
                    return Ok(new WarehouseListResponse { Success = false, Message = "Inventário e equipe inválidos." });
                }

                var result = _inventoryService.GetEnderecos(invCode, team.Trim().ToUpper());
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new WarehouseListResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpPost("validar-endereco")]
        public IActionResult ValidarEndereco([FromBody] ValidateAddressRequest request)
        {
            try
            {
                if (request.InvCode <= 0 || string.IsNullOrWhiteSpace(request.Team) || string.IsNullOrWhiteSpace(request.Barcode))
                {
                    return Ok(new ValidateAddressResponse { Success = false, Message = "Dados para validação do endereço incompletos." });
                }

                var result = _inventoryService.ValidarEndereco(request);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new ValidateAddressResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpPost("validar-item")]
        public IActionResult ValidarItem([FromBody] ValidateItemRequest request)
        {
            try
            {
                if (request.InvCode <= 0 || string.IsNullOrWhiteSpace(request.WhsCode) || string.IsNullOrWhiteSpace(request.Barcode))
                {
                    return Ok(new ValidateItemResponse { Success = false, Message = "Dados para validação do item incompletos." });
                }

                var result = _inventoryService.ValidarItem(request);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new ValidateItemResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpPost("informa-qtd")]
        public IActionResult InformaQtd([FromBody] InformaQtdRequest request)
        {
            try
            {
                if (request.InvCode <= 0 || string.IsNullOrWhiteSpace(request.WhsCode) || string.IsNullOrWhiteSpace(request.ItemCode))
                {
                    return Ok(new BasicResponse { Success = false, Message = "Dados da contagem incompletos." });
                }

                var result = _inventoryService.InformaQtdMaterial(request);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new BasicResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpPost("mudar-endereco")]
        public IActionResult MudarEndereco([FromBody] MudarEnderecoRequest request)
        {
            try
            {
                if (request.InvCode <= 0 || string.IsNullOrWhiteSpace(request.WhsCode))
                {
                    return Ok(new BasicResponse { Success = false, Message = "Dados para mudança de endereço incompletos." });
                }

                var result = _inventoryService.MudarEndereco(request);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new BasicResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }

        [HttpPost("zerar-item")]
        public IActionResult ZerarItem([FromBody] ZerarItemRequest request)
        {
            try
            {
                if (request.InvCode <= 0 || string.IsNullOrWhiteSpace(request.WhsCode) || string.IsNullOrWhiteSpace(request.ItemCode))
                {
                    return Ok(new BasicResponse { Success = false, Message = "Dados para zerar o item incompletos." });
                }

                var result = _inventoryService.ZerarItem(request);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return Ok(new BasicResponse { Success = false, Message = $"Erro no servidor: {ex.Message}" });
            }
        }
    }
}
