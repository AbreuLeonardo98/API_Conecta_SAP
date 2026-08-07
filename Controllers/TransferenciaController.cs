using Microsoft.AspNetCore.Mvc;
using System;
using System.Collections.Generic;
using TI_Picking.API.Models;
using TI_Picking.API.Services;

namespace TI_Picking.API.Controllers
{
    [ApiController]
    [Route("api/[controller]")]
    public class TransferenciaController : ControllerBase
    {
        private readonly TransferenciaService _transferenciaService;
        private readonly SapService _sapService;

        public TransferenciaController(TransferenciaService transferenciaService, SapService sapService)
        {
            _transferenciaService = transferenciaService;
            _sapService = sapService;
        }

        [HttpGet("garante")]
        public IActionResult GetGarante([FromQuery] bool considerarRotasBloqueadas = true)
        {
            try
            {
                var result = _transferenciaService.GetTransferenciaGarante(considerarRotasBloqueadas);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("completa")]
        public IActionResult GetCompleta()
        {
            try
            {
                var result = _transferenciaService.GetTransferenciaCompleta();
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("distribui")]
        public IActionResult GetDistribui()
        {
            try
            {
                var result = _transferenciaService.GetTransferenciaDistribui();
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("produto/{itemCode}")]
        public IActionResult GetProduto(string itemCode)
        {
            try
            {
                var result = _transferenciaService.GetDadosProduto(itemCode);
                if (result == null) return NotFound(new { Message = "Produto não encontrado" });
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }



        [HttpGet("Estoque/{Codigo}")]
        public IActionResult GetEstoque(string Codigo)
        {
            try
            {
                var result = _transferenciaService.GetDadosEstoque(Codigo);
                if (result == null) return NotFound(new { Message = "Estoque não encontrado" });
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("origem/{itemCode}")]
        public IActionResult GetOrigem(string itemCode, [FromQuery] string tipoOperacao, [FromQuery] bool pedindoQuantidade = false)
        {
            try
            {
                var result = _transferenciaService.GetDadosOrigem(itemCode, tipoOperacao, pedindoQuantidade);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("destino/barras/{codBarras}")]
        public IActionResult GetDestinoBarras(string codBarras)
        {
            try
            {
                var result = _transferenciaService.GetDadosDestinoCodBarras(codBarras);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("destino/item/{itemCode}")]
        public IActionResult GetDestinoItem(string itemCode, [FromQuery] string tipoOperacao)
        {
            try
            {
                var result = _transferenciaService.GetDadosDestinoItem(itemCode, tipoOperacao);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("estoque-origem/{codBarrasOrigem}")]
        public IActionResult GetEstoqueOrigem(string codBarrasOrigem)
        {
            try
            {
                var result = _transferenciaService.GetDadosEstoqueOrigem(codBarrasOrigem);
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpGet("validar-estoque")]
        public IActionResult ValidarEstoque([FromQuery] string itemCode, [FromQuery] string whsCode, [FromQuery] int quantidade)
        {
            try
            {
                var result = _transferenciaService.ValidarEstoqueOrigem(itemCode, whsCode, quantidade);
                return Ok(new { isValid = result });
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpPost("confirmar")]
        public IActionResult Confirmar([FromBody] ConfirmarTransferenciaRequest request)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(request.UsuarioWindows))
                    return BadRequest(new { Success = false, Message = "Usuário Windows inválido" });

                if (request.Transferencias == null || request.Transferencias.Count == 0)
                    return BadRequest(new { Success = false, Message = "Nenhuma transferência informada" });

                var (userSap, senhaSap) = _sapService.Login(request.UsuarioWindows);

                _transferenciaService.ConfirmarTransferencia(userSap, senhaSap, request.UsuarioWindows, request.Transferencias, request.AtualizarVencimento);

                return Ok(new { Success = true, Message = "Transferência criada com sucesso!" });
            }
            catch (Exception ex)
            {
                return BadRequest(new { Success = false, Message = ex.Message });
            }
        }

        [HttpGet("atu-pick/{codigo}")]
        public IActionResult GetAtuPickItem(string codigo)
        {
            try
            {
                var result = _transferenciaService.GetAtuPickItem(codigo);
                if (result == null) return NotFound(new { Message = "Material não cadastrado" });
                return Ok(result);
            }
            catch (Exception ex)
            {
                return BadRequest(new { Message = ex.Message });
            }
        }

        [HttpPost("atu-pick/atualizar")]
        public IActionResult AtualizarAtuPick([FromBody] AtuPickUpdateRequest request)
        {
            try
            {
                _transferenciaService.AtualizarAtuPick(request);
                return Ok(new { Success = true, Message = "Endereço Pick atualizado com sucesso!" });
            }
            catch (Exception ex)
            {
                return BadRequest(new { Success = false, Message = ex.Message });
            }
        }
    }
}
