using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Gaselia.Gpao.Core.Sap;
using SAPbobsCOM;

namespace Gaselia.Gpao.SapAddon.Infrastructure
{
    public class SapHanaQueryExecutor : IHanaQueryExecutor
    {
        private readonly Company _company;

        public SapHanaQueryExecutor(Company company)
        {
            _company = company ?? throw new ArgumentNullException(nameof(company));
        }

        public List<Dictionary<string, object>> Query(string hanaSql)
        {
            var results = new List<Dictionary<string, object>>();
            var rs = (Recordset)_company.GetBusinessObject(BoObjectTypes.BoRecordset);
            try
            {
                rs.DoQuery(hanaSql);
                while (!rs.EoF)
                {
                    var row = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < rs.Fields.Count; i++)
                    {
                        var field = rs.Fields.Item(i);
                        row[field.Name] = field.Value;
                    }
                    results.Add(row);
                    rs.MoveNext();
                }
            }
            finally
            {
                Marshal.ReleaseComObject(rs);
            }

            return results;
        }
    }
}
