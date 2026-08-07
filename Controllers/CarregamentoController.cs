using Microsoft.AspNetCore.Mvc;
using System;
using TI_Picking.API.Services;
using TI_Picking.API.Models;

namespace TI_Picking.API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class CarregamentoController : ControllerBase
    {
        private readonly CarregamentoService _carregamentoService;

        public CarregamentoController(CarregamentoService carregamentoService)
        {
            _carregamentoService = carregamentoService;
        }

        [HttpPost("viagem")]
        public IActionResult BuscarViagem([FromBody] CarregamentoViagemRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new CarregamentoViagemResponse { Sucesso = false, Mensagem = "Usuário inválido" });

                var response = _carregamentoService.BuscarViagem(request.UsuarioWindows, request.Viagem);
                
                if (!response.Sucesso)
                    return BadRequest(response);

                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new CarregamentoViagemResponse { Sucesso = false, Mensagem = ex.Message });
            }
        }

        [HttpPost("validar")]
        public IActionResult ValidarEAtualizar([FromBody] CarregamentoValidarRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new BasicResponse { Success = false, Message = "Usuário inválido" });

                var response = _carregamentoService.ValidarEAtualizar(
                    request.UsuarioWindows, 
                    request.Viagem, 
                    request.Barcode, 
                    request.Pedido, 
                    request.VolumeInformado
                );
                
                if (!response.Success)
                    return BadRequest(response);

                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }
    }
}
