using Microsoft.AspNetCore.Mvc;
using System;
using TI_Picking.API.Services;
using TI_Picking.API.Models;

namespace TI_Picking.API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class CarregamentoSobraController : ControllerBase
    {
        private readonly CarregamentoSobraService _carregamentoSobraService;

        public CarregamentoSobraController(CarregamentoSobraService carregamentoSobraService)
        {
            _carregamentoSobraService = carregamentoSobraService;
        }

        [HttpPost("validar")]
        public IActionResult ValidarEAtualizar([FromBody] CarregamentoSobraValidarRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new CarregamentoSobraValidarResponse { Success = false, Message = "Usuário inválido" });

                var response = _carregamentoSobraService.Validar(request.UsuarioWindows, request.Barcode);
                
                if (!response.Success)
                    return BadRequest(response);

                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new CarregamentoSobraValidarResponse { Success = false, Message = ex.Message });
            }
        }
    }
}
