using Microsoft.AspNetCore.Mvc;
using System;
using TI_Picking.API.Services;
using TI_Picking.API.Models;

namespace TI_Picking.API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class PickingController : ControllerBase
    {
        private readonly SapService _sapService;

        public PickingController(SapService sapService)
        {
            _sapService = sapService;
        }

        [HttpPost("login")]
        public IActionResult Login([FromBody] LoginRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new BasicResponse { Success = false, Message = "Usuário inválido" });

                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);
                
                // Em um cenário real, aqui geraríamos um JWT Token. 
                // Para simplificar a migração mantendo a lógica atual, retornamos sucesso
                // e o App móvel vai mandar o UsuarioWindows nas próximas requisições.
                return Ok(new BasicResponse { Success = true, Message = "Login efetuado com sucesso" });
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpPost("logout")]
        public IActionResult Logout([FromBody] LoginRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new BasicResponse { Success = false, Message = "Usuário inválido" });

                var response = _sapService.Logout(request.UsuarioWindows);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpGet("diagnostico-picklist")]
        public IActionResult DiagnosticoPicklist([FromQuery] string usuarioWindows)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
                var info = _sapService.DiagnosticoPicklist(userSap, senhaSap, usuarioWindows);
                return Ok(info);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpPost("start")]
        public IActionResult StartPicking([FromBody] StartPickingRequest request)
        {
            try
            {
                // 1. Pega as credenciais do SAP para esse usuário do Windows
                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);

                // 2. Chama a rotina "Insere" para criar/buscar o PickList (ped)
                Pedido ped = _sapService.Insere(userSap, senhaSap, request.UsuarioWindows, request.Deposito);
                
                // 3. Define qual é o "Local" baseado no depósito (lógica original do Form1)
                string localDeposito = "o.\"U_PickRoda\"";
                string orderDeposito = "o.\"U_PickRoda\"";
                
                if (request.Deposito == "03" || request.Deposito == "10" || request.Deposito == "06" || request.Deposito == "12" || request.Deposito == "15")
                {
                    localDeposito = "o.\"U_BLOCO_PIC\" || ' / ' || o.\"U_SEQUENCIA_PIC\"";
                    orderDeposito = "o.\"U_BLOCO_PIC\",o.\"U_SEQUENCIA_PIC\"";
                }
                else if (request.Deposito == "08")
                {
                    localDeposito = "o.\"U_PickVe\"";
                    orderDeposito = "o.\"U_PickVe\"";
                }
                else if (request.Deposito == "09")
                {
                    localDeposito = "o.\"U_PickCa\"";
                    orderDeposito = "o.\"U_PickCa\"";
                }

                // 4. Chama a rotina "Popular" para trazer a lista de itens e totalizadores
                PickingResponse response = _sapService.Popular(userSap, senhaSap, ped, request.Deposito, localDeposito, orderDeposito);
                
                response.Status = "Success";
                return Ok(response);
            }
            catch (Exception ex)
            {
                // Retorna o erro capturado (ex: "Nenhum Pedido a ser separado no momento")
                return BadRequest(new { Status = "Error", Message = ex.Message });
            }
        }

        [HttpPost("pickItem")]
        public IActionResult PickItem([FromBody] PickItemRequest request)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);
                
                BasicResponse response = _sapService.FinalizarItem(userSap, senhaSap, request);
                
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpPost("encerrar")]
        public IActionResult EncerrarPedido([FromBody] EncerrarPedidoRequest request)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);
                
                BasicResponse response = _sapService.FinalizaPedido(userSap, senhaSap, request);
                
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpGet("lista-recuperaveis")]
        public IActionResult ListaRecuperaveis([FromQuery] string usuarioWindows)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
                var lista = _sapService.ListaRecuperaveis(userSap, senhaSap);
                return Ok(lista);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Success = false, Message = ex.Message });
            }
        }

        [HttpPost("abandonar")]
        public IActionResult AbandonarPedido([FromBody] AbandonarPedidoRequest request)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);
                var response = _sapService.AbandonarPedido(userSap, senhaSap, request.UsuarioWindows, request.AbsEntry);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpGet("status-finalizacao")]
        public IActionResult ObterStatusFinalizacao([FromQuery] string usuarioWindows, [FromQuery] int docEntry, [FromQuery] int absEntry)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
                var response = _sapService.ObterStatusFinalizacao(userSap, senhaSap, docEntry, absEntry);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpPost("reabrir")]
        public IActionResult ReabrirPedido([FromBody] AbandonarPedidoRequest request)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);
                var response = _sapService.ReabrirPedido(userSap, senhaSap, request.AbsEntry);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new BasicResponse { Success = false, Message = ex.Message });
            }
        }

        [HttpGet("recuperar")]
        public IActionResult RecuperarPedido([FromQuery] string usuarioWindows, [FromQuery] int absEntry)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
                var response = _sapService.RecuperarPedido(userSap, senhaSap, usuarioWindows, absEntry);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Sucesso = false, Mensagem = ex.Message });
            }
        }

        [HttpGet("caixas-esperadas")]
        public IActionResult CaixasEsperadas([FromQuery] string usuarioWindows, [FromQuery] int absEntry)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
                var caixas = _sapService.GetCaixasEsperadas(userSap, senhaSap, absEntry);
                return Ok(new { Caixas = caixas });
            }
            catch (Exception ex)
            {
                return BadRequest(new { Success = false, Message = ex.Message });
            }
        }

        [HttpGet("dados-encerramento")]
        public IActionResult ObterDadosEncerramento([FromQuery] string usuarioWindows, [FromQuery] int absEntry, [FromQuery] int docEntry = 0)
        {
            try
            {
                var (userSap, senhaSap) = _sapService.Login(usuarioWindows);
                var response = _sapService.ObterDadosEncerramento(userSap, senhaSap, absEntry, docEntry);
                return Ok(response);
            }
            catch (Exception ex)
            {
                return BadRequest(new DadosEncerramentoResponse { Sucesso = false, Mensagem = ex.Message });
            }
        }
    }


    public class AbandonarPedidoRequest
    {
        public string UsuarioWindows { get; set; }
        public int AbsEntry { get; set; }
    }

    public class LoginRequest
    {
        public string UsuarioWindows { get; set; }
    }

    public class StartPickingRequest
    {
        public string UsuarioWindows { get; set; }
        public string Deposito { get; set; }
    }
}
