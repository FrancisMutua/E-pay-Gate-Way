using Newtonsoft.Json;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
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
                string invoice_item_id = Request.QueryString["x"] + "";
                if (string.IsNullOrEmpty(invoice_item_id))
                {
                    lblNoDoc.InnerText = "Parameter x(invoice_item_id) is required!";
                    return;
                }
                string doc_type = (Request.QueryString["dt"] + "").Trim().ToLower();
                string pv_no = (Request.QueryString["pv_no"] + "").Trim().ToLower();
                if (string.IsNullOrEmpty(pv_no))
                {
                    /*lblNoDoc.InnerText = "Parameter pv_no(Payment Voucher Number) is required!";
                    return;*/
                }
                var url = Helper.CTS_Docs_Base_Url + invoice_item_id;
                /*var url = $"http://10.200.5.175/cts_erp/Oauth2/Auth/get_refund_docs_base_64_erp?fee_invoice_item_id={invoice_item_id}";
                if (Request.Url.AbsoluteUri.Contains("erpedmsappsev.court.go.ke:92"))
                    url = $"https://cts.court.go.ke/Oauth2/Auth/get_refund_docs_base_64_erp?fee_invoice_item_id={invoice_item_id}";*/
                Helper.writeToFile("RawUrl=" + Request.Url.AbsoluteUri + " url=" + url, "ViewRVOrderURL.txt");
                var client = new HttpClient();
                client.DefaultRequestHeaders.Authorization = new AuthenticationHeaderValue("Bearer", "0b84a512b6ea40d9aa71027fd3dd46d898e2ae5c");
                client.DefaultRequestHeaders.Add("Cookie", "ci_session=13670fd6be42602ff7d3d1d28f00e103fb33c3cc; ci_session=306etalkbr38du0e19ml2sln0ld7evmc");

                var response = await client.GetAsync(url);
                response.EnsureSuccessStatusCode();
                var respcontent = await response.Content.ReadAsStringAsync();

                Helper.writeToFile(respcontent, "respcontentViewOrder.txt");
                // Deserialize the JSON response into an object
                var responseObj = JsonConvert.DeserializeObject<Response>(respcontent);
                // Extract the values
                bool success = responseObj.Success;
                int statusCode = responseObj.StatusCode;
                string base64String = "";
                string mime = "application/pdf";
                if (string.IsNullOrEmpty(doc_type))
                {
                    lblNoDoc.InnerText = "Parameter dt(document type) is required!";
                    return;
                }
                if (success)
                {
                    if (doc_type.Equals("id_no"))
                    {
                        base64String = responseObj.RefundFiles.IdDocBase64 + "";
                        mime = (responseObj.RefundFiles.id_doc_mime + "").Trim();
                    }
                    if (doc_type.Equals("receipt"))
                    {
                        base64String = responseObj.RefundFiles.ManualReceiptBase64 + "";
                        mime = (responseObj.RefundFiles.manual_receipt_mime + "").Trim();
                    }
                    if (doc_type.Equals("court_order"))
                        base64String = responseObj.RefundFiles.CourtOrderBase64;
                    Helper.writeToFile(base64String, "base64StringViewOrder.txt");
                    Helper.writeToFile(mime, doc_type + "_MIME.txt");
                    if (!string.IsNullOrEmpty(base64String))
                    {
                        lbl_base64.InnerText = base64String;
                        lblMime.InnerText = mime;
                        // Inject the Base64 string into a hidden field or directly into a JavaScript block
                        // ClientScript.RegisterStartupScript(this.GetType(), "base64ImageScript", $"<script>var base64Image = '{base64String}';var mimetype = '{mime}'; base64ToImage(base64Image,mimetype);</script>", false);
                        //documentIframe.Attributes["src"] = $"data:" + mime + ";base64," + base64String;

                        try
                        {
                            if (string.IsNullOrEmpty(pv_no))
                                return;
                            //Upload The Document to Sharepoint
                            var client_Edms = new HttpClient();
                            var request_Edms = new HttpRequestMessage(HttpMethod.Post, Helper.Doc_Upload_API);
                            // Create an instance of the UploadRequest class and populate it with values
                            string ext = GetFileExtensionFromMimeType(mime);
                            string filename = pv_no.Replace("-", "_") + "_" + doc_type + ext;
                            var uploadRequest = new UploadRequest
                            {
                                FileBase64String = base64String,
                                FileName = filename,
                                Module = "BMA",
                                DocumentNo = pv_no,
                                DocumentType = doc_type.Replace("_", " "),
                                Description = doc_type,
                                TableId = "57238"
                            };

                            // Serialize the object to a JSON string
                            var json = JsonConvert.SerializeObject(uploadRequest);
                            var content_Edms = new StringContent(json, Encoding.UTF8, "application/json");
                            request_Edms.Content = content_Edms;
                            var response_Edms = await client.SendAsync(request_Edms);
                            response_Edms.EnsureSuccessStatusCode();
                            var respcontent_Edms = await response_Edms.Content.ReadAsStringAsync();
                            Helper.writeToFile(respcontent_Edms, "respcontent_Edms.txt");
                        }
                        catch (Exception ex)
                        {
                            Helper.writeToFile(ex.Message, "respcontent_EdmsERR.txt");
                        }
                    }
                    else
                    {
                        lblNoDoc.InnerText = "File Not Found";
                        //documentIframe.Visible = false;
                    }
                }
                else
                {
                    lblNoDoc.InnerText = "File Not Found";
                    //documentIframe.Visible = false;
                }
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "ViewOrderErr.txt");
                lblNoDoc.InnerText = "Error Message: " + ex.Message;
            }
        }
        public static string GetFileExtensionFromMimeType(string mimeType)
        {
            var mimeTypes = new Dictionary<string, string>(StringComparer.InvariantCultureIgnoreCase)
                {
                    { "application/pdf", ".pdf" },
                    { "image/jpeg", ".jpg" },
                    { "image/png", ".png" },
                    { "text/plain", ".txt" },
                    { "application/msword", ".doc" },
                    { "application/vnd.openxmlformats-officedocument.wordprocessingml.document", ".docx" },
                    { "application/vnd.ms-excel", ".xls" },
                    { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", ".xlsx" },
                    { "application/zip", ".zip" },
                    { "application/json", ".json" },
                    { "audio/mpeg", ".mp3" },
                    { "video/mp4", ".mp4" }
                    // Add other MIME types as needed
                };

            if (mimeTypes.TryGetValue(mimeType, out string extension))
            {
                return extension;
            }

            return null; // Return null if MIME type is not recognized
        }

    }

    // Class representing the refund_files object
    public class RefundFiles
    {
        [JsonProperty("id_doc_base64")]
        public string IdDocBase64 { get; set; }
        [JsonProperty("id_doc_mime")]
        public string id_doc_mime { get; set; }

        [JsonProperty("manual_receipt_base64")]
        public string ManualReceiptBase64 { get; set; }
        [JsonProperty("manual_receipt_mime")]
        public string manual_receipt_mime { get; set; }

        [JsonProperty("court_order_base64")]
        public string CourtOrderBase64 { get; set; }
    }

    // Class representing the entire response
    public class Response
    {
        [JsonProperty("success")]
        public bool Success { get; set; }

        [JsonProperty("status_code")]
        public int StatusCode { get; set; }

        [JsonProperty("refund_files")]
        public RefundFiles RefundFiles { get; set; }
    }
    public class UploadRequest
    {
        public string FileBase64String { get; set; }
        public string FileName { get; set; }
        public string Module { get; set; }
        public string DocumentNo { get; set; }
        public string DocumentType { get; set; }
        public string Description { get; set; }
        public string TableId { get; set; }
    }
}