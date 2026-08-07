using SAPbobsCOM;
using System.Collections.Concurrent;

namespace TI_Picking.API.Services
{
    public class SapConnectionManager
    {
        private readonly ConcurrentDictionary<string, Company> _companies = new();
        private readonly object _connectLock = new object();
        private readonly Microsoft.Extensions.Configuration.IConfiguration _configuration;

        public SapConnectionManager(Microsoft.Extensions.Configuration.IConfiguration configuration)
        {
            _configuration = configuration;
        }

        public Company GetConnection(string userSap, string senhaSap)
        {
            if (_companies.TryGetValue(userSap, out var company))
            {
                if (company.Connected)
                    return company;
            }

            lock (_connectLock)
            {
                if (_companies.TryGetValue(userSap, out company) && company.Connected)
                    return company;

                company = new Company();
                company.DbServerType = BoDataServerTypes.dst_HANADB;
                company.Server = _configuration["SapSettings:Server"] ?? "YOUR_SERVER:30013";
                company.UseTrusted = false;
                company.DbUserName = _configuration["SapSettings:DbUserName"] ?? "SYSTEM";
                company.DbPassword = _configuration["SapSettings:DbPassword"] ?? "YOUR_PASSWORD";
                company.CompanyDB = _configuration["SapSettings:CompanyDB"] ?? "YOUR_COMPANY_DB";
                company.UserName = userSap;
                company.Password = senhaSap;

                int result = company.Connect();
                if (result != 0)
                {
                    company.GetLastError(out int errCode, out string errMsg);
                    throw new Exception($"Erro ao conectar no SAP ({errCode}): {errMsg}");
                }

                _companies[userSap] = company;
                return company;
            }
        }

        public void Disconnect(string userSap)
        {
            if (_companies.TryRemove(userSap, out var company))
            {
                if (company.Connected)
                {
                    try
                    {
                        company.Disconnect();
                    }
                    catch
                    {
                        // Ignora erro ao desconectar
                    }
                }
            }
        }
    }
}
