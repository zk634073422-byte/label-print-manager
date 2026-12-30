using System;
using System.Collections.Generic;
using System.IO;

namespace LabelTool
{
    public class CustomerRecord
    {
        public string Id = Guid.NewGuid().ToString("N");
        public string Code = "";
        public string Name = "";
        public string Notes = "";
        public List<string> Groups = new List<string>();
        public bool Enabled = true;
        public int SortOrder;
        public DateTime CreatedAt = DateTime.Now;
        public DateTime UpdatedAt = DateTime.Now;
    }

    public class SchemeRecord
    {
        public string Id = Guid.NewGuid().ToString("N");
        public string CustomerId = "";
        public string Name = "";
        public bool Enabled = true;
        public bool IsDefault;
        public bool Favorite;
        public int SortOrder;
        public string Notes = "";
        public string Group = "";
        public string CommonGroup = "";
        public int UseCount;
        public DateTime LastUsedAt;
        public string LastStatus = "未校验";
        public string LastStatusReason = "";
        // The values below mirror the per-scheme AppSettings file for fast
        // card/list rendering.  The settings file remains the authoritative
        // source for printing behaviour.
        public string ExcelPath = "";
        public string SheetName = "";
        public string TemplatePath = "";
        public string PrinterName = "";
        public string PrintSpeed = "";
        public string PrintDensity = "";
        public DateTime CreatedAt = DateTime.Now;
        public DateTime UpdatedAt = DateTime.Now;
    }

    public class ManagerOptions
    {
        public string LastCustomerId = "";
        public string LastSchemeId = "";
        public bool LastUsedCommonTags = true;
        public int CardSizeLevel = 1;
        public string Language = Localization.Chinese;
    }

    public class ManagerData
    {
        public List<string> CommonGroups = new List<string>();
        public List<CustomerRecord> Customers = new List<CustomerRecord>();
        public List<SchemeRecord> Schemes = new List<SchemeRecord>();
        public ManagerOptions Options = new ManagerOptions();

        public CustomerRecord FindCustomer(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            for (int i = 0; i < Customers.Count; i++)
            {
                if (Customers[i].Id == id) return Customers[i];
            }
            return null;
        }

        public SchemeRecord FindScheme(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            for (int i = 0; i < Schemes.Count; i++)
            {
                if (Schemes[i].Id == id) return Schemes[i];
            }
            return null;
        }

        public List<SchemeRecord> SchemesFor(string customerId)
        {
            List<SchemeRecord> list = new List<SchemeRecord>();
            for (int i = 0; i < Schemes.Count; i++)
            {
                if (Schemes[i].CustomerId == customerId) list.Add(Schemes[i]);
            }
            return list;
        }

        public int CountSchemes(string customerId, bool enabledOnly)
        {
            int n = 0;
            for (int i = 0; i < Schemes.Count; i++)
            {
                if (Schemes[i].CustomerId != customerId) continue;
                if (!enabledOnly || Schemes[i].Enabled) n++;
            }
            return n;
        }

        public int CountFavorites()
        {
            int n = 0;
            for (int i = 0; i < Schemes.Count; i++)
            {
                if (Schemes[i].Favorite && Schemes[i].Enabled) n++;
            }
            return n;
        }

        public int CountEnabledSchemes()
        {
            int n = 0;
            for (int i = 0; i < Schemes.Count; i++)
            {
                if (Schemes[i].Enabled) n++;
            }
            return n;
        }

        public int CountAbnormalSchemes()
        {
            int n = 0;
            for (int i = 0; i < Schemes.Count; i++)
            {
                if (Schemes[i].Enabled && !ManagerStore.IsNormalStatus(Schemes[i].LastStatus)) n++;
            }
            return n;
        }

        public int CountAbnormalCustomers()
        {
            int n = 0;
            for (int i = 0; i < Customers.Count; i++)
            {
                CustomerRecord c = Customers[i];
                if (!c.Enabled) continue;
                if (ManagerStore.GetCustomerStatus(c, SchemesFor(c.Id)) != "正常") n++;
            }
            return n;
        }

        public string NextCustomerCode()
        {
            int max = 0;
            for (int i = 0; i < Customers.Count; i++)
            {
                string c = Customers[i].Code ?? "";
                if (c.Length > 3 && c.StartsWith("CUS", StringComparison.OrdinalIgnoreCase))
                {
                    int n;
                    if (int.TryParse(c.Substring(3), out n) && n > max) max = n;
                }
            }
            return "CUS" + (max + 1).ToString("000");
        }
    }
}
