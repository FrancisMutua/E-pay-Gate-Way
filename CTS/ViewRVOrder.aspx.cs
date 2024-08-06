using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Threading.Tasks;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;

namespace SharepointApp.CTS
{
    public partial class ViewRVOrder : System.Web.UI.Page
    {
        protected async void Page_Load(object sender, EventArgs e)
        {
            Helper.writeToFile("Calling", "ViewRVOrder1.txt");
            await LoadDataAsync();
            Helper.writeToFile("Called", "ViewRVOrder2.txt");
        }
        private async Task LoadDataAsync()
        {
            try
            {
                string invoice_item_id = Request.QueryString["x"] ?? "";
                var url = $"http://10.200.5.175/cts_erp/Oauth2/Auth/get_refund_order_base_64_erp?fee_invoice_item_id={invoice_item_id}";

                var client = new HttpClient();
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", "0b84a512b6ea40d9aa71027fd3dd46d898e2ae5c");
                client.DefaultRequestHeaders.Add("Cookie", "ci_session=13670fd6be42602ff7d3d1d28f00e103fb33c3cc; ci_session=306etalkbr38du0e19ml2sln0ld7evmc");

                var response = await client.GetAsync(url);
                response.EnsureSuccessStatusCode();
                var respcontent = await response.Content.ReadAsStringAsync();

                Helper.writeToFile(respcontent, "respcontentViewOrder.txt");
                var transResponse = JsonConvert.DeserializeObject<TransactionResponse>(respcontent);
                string base64String = transResponse?.base64 ?? "";

                Helper.writeToFile(base64String, "base64StringViewOrder.txt");
                documentIframe.Attributes["src"] = $"data:application/pdf;base64,{base64String}";
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "ViewOrderErr.txt");
            }
        }
    }
    public class TransactionResponse
    {
        public bool success { get; set; }
        public int status_code { get; set; }
        public string file_url { get; set; }
        public string base64 { get; set; }
    }
}