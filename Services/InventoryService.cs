using System;
using System.Collections.Generic;
using System.Data;
using System.Runtime.InteropServices;
using TI_Picking.API.Models;

namespace TI_Picking.API.Services
{
    public class InventoryService
    {
        private readonly Microsoft.Extensions.Configuration.IConfiguration _configuration;

        public InventoryService(Microsoft.Extensions.Configuration.IConfiguration configuration)
        {
            _configuration = configuration;
        }

        private string ConnectionString => _configuration.GetConnectionString("HanaDbConnection") ?? "DSN=YOUR_DSN;UID=YOUR_USER;PWD=YOUR_PASSWORD;";

        #region User & Session Validation

        public BasicResponse ValidateUser(string usuarioWindows)
        {
            if (string.IsNullOrWhiteSpace(usuarioWindows))
            {
                return new BasicResponse { Success = false, Message = "Usuário Windows não pode ser vazio." };
            }

            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                string sql = $@"SELECT ""U_usersap"" FROM ""@TBUSUARIOS"" WHERE ""U_userwindows"" = '{usuarioWindows.Trim()}'";
                cn.CommandTimeout = 120;
                ADODB.Recordset rs = cn.Execute(sql, out object _);

                if (rs != null && !rs.EOF)
                {
                    return new BasicResponse { Success = true, Message = "Usuário autenticado com sucesso." };
                }
                else
                {
                    return new BasicResponse { Success = false, Message = $"Usuário Windows '{usuarioWindows}' não mapeado na tabela @TBUSUARIOS do SAP." };
                }
            }
            catch (Exception ex)
            {
                return new BasicResponse { Success = false, Message = $"Erro ao validar usuário no SAP: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        public InventoryResponse GetOrCreateActiveSession(string usuarioWindows)
        {
            var userCheck = ValidateUser(usuarioWindows);
            if (!userCheck.Success)
            {
                return new InventoryResponse { Success = false, Message = userCheck.Message };
            }

            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string queryActive = @"SELECT ""Code"", ""Name"", ""Type"", ""Date"", ""Status"" FROM ""LA_Inv"" WHERE ""Status"" = 'O' ORDER BY ""Code"" DESC";
                ADODB.Recordset rs = cn.Execute(queryActive, out object _);

                if (rs != null && !rs.EOF)
                {
                    var session = new InventorySession
                    {
                        Code = rs.Fields["Code"].Value?.ToString() ?? "",
                        Name = rs.Fields["Name"].Value?.ToString() ?? "",
                        Type = rs.Fields["Type"].Value?.ToString() ?? "",
                        Date = rs.Fields["Date"].Value?.ToString() ?? "",
                        Status = rs.Fields["Status"].Value?.ToString() ?? ""
                    };

                    return new InventoryResponse
                    {
                        Success = true,
                        Message = "Sessão de inventário ativa localizada.",
                        Session = session
                    };
                }

                string queryNextCode = @"SELECT COALESCE(MAX(CAST(""Code"" AS INT)), 0) + 1 AS ""NextCode"" FROM ""LA_Inv""";
                ADODB.Recordset rsCode = cn.Execute(queryNextCode, out object _);
                int nextCode = 1;
                if (rsCode != null && !rsCode.EOF)
                {
                    string val = rsCode.Fields["NextCode"].Value?.ToString() ?? "";
                    if (int.TryParse(val, out int parsedCode))
                    {
                        nextCode = parsedCode;
                    }
                }

                string todayDate = DateTime.Now.ToString("yyyy-MM-dd");
                string insertSql = $@"INSERT INTO ""LA_Inv"" (""Code"", ""Name"", ""Type"", ""Date"", ""Status"") VALUES ('{nextCode}', 'Rotativo', 'R', '{todayDate}', 'O')";
                cn.Execute(insertSql, out object _);

                var newSession = new InventorySession
                {
                    Code = nextCode.ToString(),
                    Name = "Rotativo",
                    Type = "R",
                    Date = todayDate,
                    Status = "O"
                };

                return new InventoryResponse
                {
                    Success = true,
                    Message = "Novo inventário rotativo gerado com sucesso.",
                    Session = newSession
                };
            }
            catch (Exception ex)
            {
                return new InventoryResponse { Success = false, Message = $"Erro ao acessar LA_Inv no SAP HANA: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        #endregion

        #region Inventories & Teams

        public InventoryListResponse GetActiveInventories()
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;
                string sql = @"SELECT ""Code"", ""Name"", ""Type"" FROM ""LA_Inv"" WHERE ""Status"" = 'O' ORDER BY ""Code"" DESC";
                ADODB.Recordset rs = cn.Execute(sql, out object _);

                var list = new List<InventoryHeader>();
                while (rs != null && !rs.EOF)
                {
                    list.Add(new InventoryHeader
                    {
                        Code = rs.Fields["Code"].Value?.ToString() ?? "",
                        Name = rs.Fields["Name"].Value?.ToString() ?? "",
                        Type = rs.Fields["Type"].Value?.ToString() ?? ""
                    });
                    rs.MoveNext();
                }

                return new InventoryListResponse { Success = true, Inventories = list };
            }
            catch (Exception ex)
            {
                return new InventoryListResponse { Success = false, Message = $"Erro ao carregar inventários: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        public BasicResponse SelectInventoryAndTeam(int invCode, string team)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string queryType = $@"SELECT ""Type"" FROM ""LA_Inv"" WHERE ""Code"" = '{invCode}'";
                ADODB.Recordset rsType = cn.Execute(queryType, out object _);

                if (rsType == null || rsType.EOF)
                {
                    return new BasicResponse { Success = false, Message = "Inventário não localizado." };
                }

                string type = rsType.Fields["Type"].Value?.ToString() ?? "R";

                if (type == "G")
                {
                    EscolheEnderecosGeral(cn, invCode, team);
                }
                else
                {
                    string checkCount = $@"SELECT COUNT(*) as qtd FROM ""LA_InvF"" WHERE ""InvCode"" = '{invCode}' AND ""Team"" = '{team}' AND ""Counted"" IS NULL AND TO_DATE(""Date"") = TO_DATE(Now())";
                    ADODB.Recordset rsCheck = cn.Execute(checkCount, out object _);
                    int count = 0;
                    if (rsCheck != null && !rsCheck.EOF)
                    {
                        string val = rsCheck.Fields["qtd"].Value?.ToString() ?? "";
                        if (int.TryParse(val, out int parsed))
                        {
                            count = parsed;
                        }
                    }

                    if (count == 0)
                    {
                        EscolheEnderecosRotativo(cn, invCode, team);
                    }
                }

                return new BasicResponse { Success = true, Message = "Inventário e equipe selecionados." };
            }
            catch (Exception ex)
            {
                return new BasicResponse { Success = false, Message = $"Erro ao selecionar inventário/equipe: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        private void EscolheEnderecosRotativo(ADODB.Connection cn, int invCode, string team)
        {
            string cfgSql = @"SELECT ""U_Valor"" FROM ""@LA_CONFIG"" WHERE ""Name"" = 'LA Inv - Novos materiais a incluir'";
            ADODB.Recordset rsCfg = cn.Execute(cfgSql, out object _);
            int maxItems = 30;
            if (rsCfg != null && !rsCfg.EOF)
            {
                string val = rsCfg.Fields["U_Valor"].Value?.ToString() ?? "";
                if (int.TryParse(val, out int parsedCfg))
                {
                    maxItems = parsedCfg;
                }
            }

            for (int i = 0; i < maxItems; i++)
            {
                string sqlItems = $@"SELECT OITW.""ItemCode"" FROM OITW INNER JOIN OITM ON OITW.""ItemCode"" = OITM.""ItemCode"" WHERE OITW.""OnHand"" > 0 AND OITW.""WhsCode"" >= '100' AND OITM.""AssetItem"" = 'N' AND OITM.""ItmsGrpCod"" IN (SELECT ""ItmsGrpCod"" FROM OITB WHERE ""ItmsGrpNam"" < '9') AND OITW.""WhsCode"" NOT IN (SELECT ""WhsCode"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{invCode}') GROUP BY OITW.""ItemCode""";
                ADODB.Recordset rsItems = cn.Execute(sqlItems, out object _);

                if (rsItems != null && !rsItems.EOF)
                {
                    string itemCode = rsItems.Fields["ItemCode"].Value?.ToString() ?? "";
                    if (!string.IsNullOrEmpty(itemCode))
                    {
                        string insertSql = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""WhsCode"", ""Team"", ""Date"") (SELECT COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + ROW_NUMBER() OVER(), '{invCode}', ""WhsCode"", '{team}', Now() FROM OITW WHERE ""OnHand"" > 0 AND ""ItemCode"" = '{itemCode}' AND ""WhsCode"" >= '100' AND ""WhsCode"" NOT IN (SELECT ""WhsCode"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{invCode}') GROUP BY ""WhsCode"")";
                        try { cn.Execute(insertSql, out object _); } catch { }
                    }
                }
            }

            // Fixed warehouses for Rotativo
            string[] fixedWhs = new[] { "03", "14", "05", "09", "08" };
            foreach (var whs in fixedWhs)
            {
                string insFixed = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""WhsCode"", ""Team"", ""Date"") SELECT TOP 1 COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + 1, '{invCode}', '{whs}', 'A', Now() FROM ""LA_Inv"" WHERE ""Code"" = '{invCode}' AND 0 IN (SELECT COUNT(*) FROM ""LA_InvF"" WHERE ""InvCode"" = '{invCode}' AND ""WhsCode"" = '{whs}' AND ""Counted"" IS NULL)";
                try { cn.Execute(insFixed, out object _); } catch { }
            }
        }

        private void EscolheEnderecosGeral(ADODB.Connection cn, int invCode, string team)
        {
            string sql = $@"SELECT OITW.""ItemCode"" FROM OITW INNER JOIN OITM ON OITW.""ItemCode"" = OITM.""ItemCode"" WHERE OITW.""OnHand"" > 0 AND (OITW.""WhsCode"" >= '100' OR OITW.""WhsCode"" IN ('03','14','05','09','08','10')) AND OITM.""AssetItem"" = 'N' AND OITM.""ItmsGrpCod"" IN (SELECT ""ItmsGrpCod"" FROM OITB WHERE ""ItmsGrpNam"" < '9') AND OITW.""WhsCode"" NOT IN (SELECT ""WhsCode"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{invCode}' AND ""Team"" = '{team}')";

            if (team == "C")
            {
                sql += $@" AND OITW.""WhsCode"" IN (SELECT A.""WhsCode"" FROM ""LA_InvF"" A INNER JOIN ""LA_InvF"" B ON A.""InvCode"" = B.""InvCode"" AND A.""WhsCode"" = B.""WhsCode"" AND A.""ItemCode"" = B.""ItemCode"" AND B.""Team"" = 'B' WHERE A.""Counted"" <> B.""Counted"" AND A.""InvCode"" = '{invCode}' AND A.""Team"" = 'A')";
            }
            sql += @" GROUP BY OITW.""ItemCode""";

            ADODB.Recordset rs = cn.Execute(sql, out object _);
            while (rs != null && !rs.EOF)
            {
                string itemCode = rs.Fields["ItemCode"].Value?.ToString() ?? "";
                if (!string.IsNullOrEmpty(itemCode))
                {
                    string insertSql = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""WhsCode"", ""Team"") SELECT COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + ROW_NUMBER() OVER(), '{invCode}', ""WhsCode"", '{team}' FROM OITW WHERE ""OnHand"" > 0 AND ""ItemCode"" = '{itemCode}' AND ( ""WhsCode"" >= '100' OR ""WhsCode"" IN ('03','14','05','09','08','10') ) AND ""WhsCode"" NOT IN (SELECT ""WhsCode"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{invCode}' AND ""Team"" = '{team}') GROUP BY ""WhsCode""";
                    try { cn.Execute(insertSql, out object _); } catch { }
                }
                rs.MoveNext();
            }
        }

        #endregion

        #region Warehouses / Endereços

        public WarehouseListResponse GetEnderecos(int invCode, string team)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;
                string sql = $@"SELECT ""LA_InvF"".""WhsCode"", OWHS.""WhsName"" FROM ""LA_InvF"" INNER JOIN OWHS ON ""LA_InvF"".""WhsCode"" = OWHS.""WhsCode"" WHERE ""InvCode"" = '{invCode}' AND ""Team"" = '{team}' AND ""Counted"" IS NULL ORDER BY OWHS.""WhsName""";

                ADODB.Recordset rs = cn.Execute(sql, out object _);
                var list = new List<WarehouseAddress>();
                while (rs != null && !rs.EOF)
                {
                    string whsCode = rs.Fields["WhsCode"].Value?.ToString() ?? "";
                    string whsName = rs.Fields["WhsName"].Value?.ToString() ?? "";
                    string displayName = FormatWarehouseName(whsName);

                    list.Add(new WarehouseAddress
                    {
                        WhsCode = whsCode,
                        WhsName = whsName,
                        DisplayName = displayName
                    });
                    rs.MoveNext();
                }

                return new WarehouseListResponse { Success = true, Enderecos = list };
            }
            catch (Exception ex)
            {
                return new WarehouseListResponse { Success = false, Message = $"Erro ao obter endereços: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        public ValidateAddressResponse ValidarEndereco(ValidateAddressRequest req)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string barcode = req.Barcode.Trim();
                string sqlCheck = $@"SELECT ""WhsCode"", ""WhsName"" FROM OWHS WHERE ""U_BarCode"" = '{barcode}' OR ""WhsCode"" = '{barcode}'";
                ADODB.Recordset rsWhs = cn.Execute(sqlCheck, out object _);

                if (rsWhs == null || rsWhs.EOF)
                {
                    return new ValidateAddressResponse { Success = false, Message = "Endereço não encontrado no sistema." };
                }

                string whsCode = rsWhs.Fields["WhsCode"].Value?.ToString() ?? "";
                string whsName = rsWhs.Fields["WhsName"].Value?.ToString() ?? "";

                string sqlInF = $@"SELECT ""WhsCode"" FROM ""LA_InvF"" WHERE ""WhsCode"" = '{whsCode}' AND ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}'";
                ADODB.Recordset rsInF = cn.Execute(sqlInF, out object _);

                if (rsInF == null || rsInF.EOF)
                {
                    if (req.Team == "C")
                    {
                        return new ValidateAddressResponse { Success = false, Message = "Endereço lido não foi solicitado para a Equipe C." };
                    }
                    else
                    {
                        string ins = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""WhsCode"", ""Team"") VALUES (COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + 1, '{req.InvCode}', '{whsCode}', '{req.Team}')";
                        cn.Execute(ins, out object _);
                    }
                }

                bool requiresExpiration = CheckRequiresExpiration(cn, whsName);

                return new ValidateAddressResponse
                {
                    Success = true,
                    Message = "Endereço válido.",
                    WhsCode = whsCode,
                    WhsName = whsName,
                    FormattedWhsName = FormatWarehouseName(whsName),
                    RequiresExpiration = requiresExpiration
                };
            }
            catch (Exception ex)
            {
                return new ValidateAddressResponse { Success = false, Message = $"Erro ao validar endereço: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        #endregion

        #region Items & Counting

        public ValidateItemResponse ValidarItem(ValidateItemRequest req)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string barcode = req.Barcode.Trim();
                int altFactor = CheckCodBarraAlternativo(cn, ref barcode);

                string whsCode = req.WhsCode;
                bool isSpecialWhs = isSpecialWarehouse(whsCode);

                string sqlItem = $@"SELECT ""ItemCode"", ""ItemName"", ""PurFactor1"", ""SuppCatNum"", 'S' || COALESCE(CAST(""U_SEQUENCIA_PIC"" AS NVARCHAR),'') || ' B' || COALESCE(CAST(""U_BLOCO_PIC"" AS NVARCHAR),'') AS Picking, COALESCE(""U_PickVe"",'') AS PickVe FROM OITM WHERE 1=1";

                if (isSpecialWhs)
                {
                    sqlItem += $@" AND (UPPER(""CodeBars"") = '{barcode.ToUpper()}' OR UPPER(""ItemCode"") = '{barcode.ToUpper()}')";
                }
                else
                {
                    sqlItem += $@" AND (""U_CDBARRACAIXA"" = '{barcode}' OR UPPER(""CodeBars"") = '{barcode.ToUpper()}' OR UPPER(""ItemCode"") = '{barcode.ToUpper()}')";
                }

                ADODB.Recordset rsItem = cn.Execute(sqlItem, out object _);
                if (rsItem == null || rsItem.EOF)
                {
                    string msg = isSpecialWhs ? "Cód de Barra da UNIDADE não cadastrado para nenhum item" : "Cód de Barra da CAIXA não cadastrado para nenhum item";
                    return new ValidateItemResponse { Success = false, Message = msg };
                }

                string itemCode = rsItem.Fields["ItemCode"].Value?.ToString() ?? "";
                string itemName = rsItem.Fields["ItemName"].Value?.ToString() ?? "";
                string suppCatNum = rsItem.Fields["SuppCatNum"].Value?.ToString() ?? "";
                double purFactor = 1;
                string labelQtd = "Qtd CX";
                string pickingBloco = "";

                if (whsCode == "03" || whsCode == "05" || whsCode == "09" || whsCode == "10")
                {
                    purFactor = 1;
                    labelQtd = "Qtd UN";
                    pickingBloco = rsItem.Fields["Picking"].Value?.ToString() ?? "";
                }
                else if (whsCode == "08")
                {
                    purFactor = 1;
                    labelQtd = "Qtd UN";
                    pickingBloco = rsItem.Fields["PickVe"].Value?.ToString() ?? "";
                }
                else
                {
                    double.TryParse(rsItem.Fields["PurFactor1"].Value?.ToString(), out purFactor);
                    if (purFactor <= 0) purFactor = 1;
                    labelQtd = "Qtd CX";
                }

                if (altFactor > 0)
                {
                    purFactor = altFactor;
                }

                // Check previously counted qty
                string sqlCounted = $@"SELECT ""Counted"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}' AND ""ItemCode"" = '{itemCode}' AND ""WhsCode"" = '{whsCode}' AND TO_DATE(""Date"") = TO_DATE(Now())";
                ADODB.Recordset rsCounted = cn.Execute(sqlCounted, out object _);
                string counted = "0";
                if (rsCounted != null && !rsCounted.EOF)
                {
                    counted = rsCounted.Fields["Counted"].Value?.ToString() ?? "0";
                }

                string sqlWhsName = $@"SELECT ""WhsName"" FROM OWHS WHERE ""WhsCode"" = '{whsCode}'";
                ADODB.Recordset rsWhsName = cn.Execute(sqlWhsName, out object _);
                string whsName = "";
                if (rsWhsName != null && !rsWhsName.EOF)
                {
                    whsName = rsWhsName.Fields["WhsName"].Value?.ToString() ?? "";
                }
                bool reqExp = CheckRequiresExpiration(cn, whsName);

                return new ValidateItemResponse
                {
                    Success = true,
                    Message = "Item localizado.",
                    ItemCode = itemCode,
                    SuppCatNum = suppCatNum,
                    ItemName = itemName,
                    PurFactor = purFactor,
                    LabelQtd = labelQtd,
                    PickingBloco = pickingBloco,
                    Counted = counted,
                    RequiresExpiration = reqExp
                };
            }
            catch (Exception ex)
            {
                return new ValidateItemResponse { Success = false, Message = $"Erro ao validar item: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        public BasicResponse InformaQtdMaterial(InformaQtdRequest req)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string cleanItemCode = req.ItemCode.Trim();

                // 1. Get sequence
                string sqlSeq = $@"SELECT TOP 1 ""Sequence"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{req.InvCode}' AND ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}' ORDER BY ""Sequence"" DESC";
                ADODB.Recordset rsSeq = cn.Execute(sqlSeq, out object _);
                int sequence = 1;
                if (rsSeq != null && !rsSeq.EOF)
                {
                    string val = rsSeq.Fields["Sequence"].Value?.ToString() ?? "";
                    if (int.TryParse(val, out int pSeq))
                    {
                        sequence = pSeq + 1;
                    }
                }

                // 2. Get OnHand
                string sqlOnHand = $@"SELECT ""OnHand"" FROM OITW WHERE ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}'";
                ADODB.Recordset rsOnHand = cn.Execute(sqlOnHand, out object _);
                double onHand = 0;
                if (rsOnHand != null && !rsOnHand.EOF)
                {
                    string val = rsOnHand.Fields["OnHand"].Value?.ToString() ?? "";
                    if (double.TryParse(val, out double pOnHand))
                    {
                        onHand = pOnHand;
                    }
                }

                // Subtract picking orders
                string sqlPicked = $@"SELECT SUM(r1.""Quantity"") AS qtd FROM ORDR r INNER JOIN RDR1 r1 ON r.""DocEntry"" = r1.""DocEntry"" WHERE r.""DocStatus"" = 'O' AND ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}' AND r1.""PickStatus"" = 'Y'";
                ADODB.Recordset rsPicked = cn.Execute(sqlPicked, out object _);
                if (rsPicked != null && !rsPicked.EOF)
                {
                    string val = rsPicked.Fields["qtd"].Value?.ToString() ?? "";
                    if (double.TryParse(val, out double pPicked))
                    {
                        onHand -= pPicked;
                    }
                }

                // Calculated total counted
                double totalCounted = req.Qtd * req.PurFactor;

                // 3. Check existing today
                string sqlCheckToday = $@"SELECT ""Counted"" FROM ""LA_InvF"" WHERE ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}' AND ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}' AND TO_DATE(""Date"") = TO_DATE(Now())";
                ADODB.Recordset rsToday = cn.Execute(sqlCheckToday, out object _);

                if (rsToday == null || rsToday.EOF)
                {
                    string sqlInvalidate = $@"UPDATE ""LA_InvF"" SET ""Valid"" = 'N' WHERE ""InvCode"" = '{req.InvCode}' AND ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}'";
                    cn.Execute(sqlInvalidate, out object _);

                    string insSql;
                    if (!string.IsNullOrEmpty(req.DueDate))
                    {
                        insSql = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""ItemCode"", ""WhsCode"", ""Quantity"", ""Counted"", ""Date"", ""Team"", ""Sequence"", ""Valid"", ""DueDate"") VALUES (COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + 1, '{req.InvCode}', '{cleanItemCode}', '{req.WhsCode}', '{onHand}', '{totalCounted}', Now(), '{req.Team}', '{sequence}', 'S', '{req.DueDate}')";
                    }
                    else
                    {
                        insSql = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""ItemCode"", ""WhsCode"", ""Quantity"", ""Counted"", ""Date"", ""Team"", ""Sequence"", ""Valid"") VALUES (COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + 1, '{req.InvCode}', '{cleanItemCode}', '{req.WhsCode}', '{onHand}', '{totalCounted}', Now(), '{req.Team}', '{sequence}', 'S')";
                    }
                    cn.Execute(insSql, out object _);
                }
                else
                {
                    string countedFormula = req.Overwrite ? $"{totalCounted}" : $"\"Counted\" + {totalCounted}";
                    string updSql = $@"UPDATE ""LA_InvF"" SET ""Counted"" = {countedFormula}, ""Quantity"" = {onHand}, ""Date"" = Now()";
                    if (!string.IsNullOrEmpty(req.DueDate))
                    {
                        updSql += $@", ""DueDate"" = '{req.DueDate}'";
                    }
                    updSql += $@" WHERE ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}' AND ""Valid"" = 'S' AND ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}' AND TO_DATE(""Date"") = TO_DATE(Now())";
                    cn.Execute(updSql, out object _);
                }

                return new BasicResponse { Success = true, Message = "Quantidade informada com sucesso." };
            }
            catch (Exception ex)
            {
                return new BasicResponse { Success = false, Message = $"Erro ao gravar quantidade: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        public BasicResponse MudarEndereco(MudarEnderecoRequest req)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string sqlAutoZero = $@"INSERT INTO ""LA_InvF"" (""Code"", ""InvCode"", ""ItemCode"", ""WhsCode"", ""Quantity"", ""Counted"", ""Date"", ""Team"", ""Sequence"", ""Valid"") SELECT COALESCE((SELECT MAX(""Code"") FROM ""LA_InvF""), 0) + ROW_NUMBER() OVER(), '{req.InvCode}', iw.""ItemCode"", iw.""WhsCode"", iw.""OnHand"" - COALESCE(sep.""QtdSeparado"", 0), 0, Now(), '{req.Team}', -1, 'S' FROM OITW iw LEFT JOIN ""LA_QtdSeparado"" sep ON sep.""ItemCode"" = iw.""ItemCode"" AND sep.""WhsCode"" = iw.""WhsCode"" WHERE iw.""WhsCode"" = '{req.WhsCode}' AND iw.""OnHand"" > 0 AND iw.""ItemCode"" NOT IN (SELECT ""ItemCode"" FROM ""LA_InvF"" WHERE ""WhsCode"" = '{req.WhsCode}' AND ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}' AND TO_DATE(""Date"") = TO_DATE(Now()) AND ""ItemCode"" IS NOT NULL)";

                if (req.Team != "C")
                {
                    try { cn.Execute(sqlAutoZero, out object _); } catch { }
                }

                string sqlUpdSeq = $@"UPDATE ""LA_InvF"" SET ""Sequence"" = (SELECT COALESCE(MAX(L.""Sequence""), 0) + 1 FROM ""LA_InvF"" L WHERE L.""InvCode"" = ""LA_InvF"".""InvCode"" AND L.""Team"" = ""LA_InvF"".""Team"" AND L.""WhsCode"" = ""LA_InvF"".""WhsCode"" AND L.""ItemCode"" = ""LA_InvF"".""ItemCode"" AND L.""Sequence"" > 0) WHERE ""Sequence"" = -1 AND ""Team"" = '{req.Team}'";
                try { cn.Execute(sqlUpdSeq, out object _); } catch { }

                string sqlCloseAddress = $@"UPDATE ""LA_InvF"" SET ""Counted"" = -1, ""Date"" = Now() WHERE ""ItemCode"" IS NULL AND ""WhsCode"" = '{req.WhsCode}' AND ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}'";
                try { cn.Execute(sqlCloseAddress, out object _); } catch { }

                return new BasicResponse { Success = true, Message = "Endereço alterado e finalizado com sucesso." };
            }
            catch (Exception ex)
            {
                return new BasicResponse { Success = false, Message = $"Erro ao mudar endereço: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        public BasicResponse ZerarItem(ZerarItemRequest req)
        {
            ADODB.Connection cn = new ADODB.Connection();
            try
            {
                cn.Open(ConnectionString);
                cn.CommandTimeout = 120;

                string cleanItemCode = req.ItemCode.Trim();
                string sql = $@"DELETE FROM ""LA_InvF"" WHERE ""InvCode"" = '{req.InvCode}' AND ""Team"" = '{req.Team}' AND ""ItemCode"" = '{cleanItemCode}' AND ""WhsCode"" = '{req.WhsCode}' AND TO_DATE(""Date"") = TO_DATE(Now())";

                cn.Execute(sql, out object _);
                return new BasicResponse { Success = true, Message = "Leitura do item excluída/zerada com sucesso." };
            }
            catch (Exception ex)
            {
                return new BasicResponse { Success = false, Message = $"Erro ao zerar item: {ex.Message}" };
            }
            finally
            {
                CloseAndRelease(cn);
            }
        }

        #endregion

        #region Helpers

        private bool CheckRequiresExpiration(ADODB.Connection cn, string whsName)
        {
            if (string.IsNullOrEmpty(whsName)) return false;
            bool startsWithDigit = char.IsDigit(whsName[0]);

            try
            {
                string sql = @"SELECT ""U_Valor"" FROM ""@LA_CONFIG"" WHERE ""Name"" = 'LA Inv - Solicita Vencimento para Armazem'";
                ADODB.Recordset rs = cn.Execute(sql, out object _);

                if (rs != null && !rs.EOF)
                {
                    string valor = rs.Fields["U_Valor"].Value?.ToString() ?? "N";
                    return startsWithDigit && valor.Equals("S", StringComparison.OrdinalIgnoreCase);
                }
            }
            catch { }

            return false;
        }

        private int CheckCodBarraAlternativo(ADODB.Connection cn, ref string barcode)
        {
            string sql = $@"SELECT ""U_CodeBars"", ""U_Fator"" FROM ""@S_CDAUT"" WHERE ""U_CodeBarsAlt"" = '{barcode}'";
            ADODB.Recordset rs = cn.Execute(sql, out object _);

            if (rs != null && !rs.EOF)
            {
                string mainBarcode = rs.Fields["U_CodeBars"].Value?.ToString() ?? "";
                if (double.TryParse(rs.Fields["U_Fator"].Value?.ToString(), out double factor) && factor > 0)
                {
                    if (!string.IsNullOrEmpty(mainBarcode))
                    {
                        barcode = mainBarcode;
                    }
                    return (int)factor;
                }
            }
            return 0;
        }

        private bool isSpecialWarehouse(string whsCode)
        {
            return whsCode == "03" || whsCode == "05" || whsCode == "09" || whsCode == "08" || whsCode == "10";
        }

        private string FormatWarehouseName(string whsName)
        {
            if (whsName.Length >= 8 && long.TryParse(whsName, out _))
            {
                return $"{whsName.Substring(0, 3)} {whsName.Substring(3, 3)} {whsName.Substring(6, 2)}";
            }
            return whsName;
        }

        private void CloseAndRelease(ADODB.Connection cn)
        {
            if (cn != null)
            {
                if (cn.State == 1)
                {
                    cn.Close();
                }
                Marshal.ReleaseComObject(cn);
            }
        }

        #endregion
    }
}
