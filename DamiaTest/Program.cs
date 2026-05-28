using DamiaClient.Client;
using DamiaClient.Entities.StatCodes;
using DamiaConverter;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace DamiaTest
{
    internal class Program
    {
        static void Main(string[] args)
        {
            StatCodesClient statCodesClient = new StatCodesClient("de7761709b5b36c19a46fdb3065c9d6909ed199a");
            statCodesClient.InitializeAsync().GetAwaiter().GetResult();
            Task<StatCodesResponse> task = statCodesClient.GetAsync("3906394938", true);
            StatCodesResponse response = task.Result;
            StatCodesExcelConverter.Convert(response, "C:\\Users\\Maxxx\\Desktop\\log\\res.xlsx");
        }
    }
}
