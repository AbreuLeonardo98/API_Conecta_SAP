using Microsoft.AspNetCore.Mvc;
using System;
using TI_Picking.API.Models;
using TI_Picking.API.Services;

namespace TI_Picking.API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class EtiquetaPedidoController : ControllerBase
    {
        private readonly EtiquetaPedidoService _etiquetaPedidoService;

        public EtiquetaPedidoController(EtiquetaPedidoService etiquetaPedidoService)
        {
            _etiquetaPedidoService = etiquetaPedidoService;
        }

        [HttpPost("registrar")]
        public IActionResult Registrar([FromBody] EtiquetaPedidoRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new EtiquetaPedidoResponse { Sucesso = false, Mensagem = "Usuário inválido" });

                if (string.IsNullOrWhiteSpace(request.Barcode))
                    return BadRequest(new EtiquetaPedidoResponse { Sucesso = false, Mensagem = "Código de barras não informado" });

                var response = _etiquetaPedidoService.RegistrarEtiqueta(request.UsuarioWindows, request.Barcode);

                if (!response.Sucesso)
                    return BadRequest(response);

                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new EtiquetaPedidoResponse { Sucesso = false, Mensagem = ex.Message });
            }
        }
    }
}
