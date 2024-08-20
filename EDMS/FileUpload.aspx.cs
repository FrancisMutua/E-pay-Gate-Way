using System;
using System.Collections.Generic;
using System.Linq;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;

namespace SharepointApp.EDMS
{
    public partial class FileUpload : System.Web.UI.Page
    {
        string Module = "";
        string DocumentNo = "";
        string DocumentType = "";
        string Description = "";
        string TableId = "";
        protected void Page_Load(object sender, EventArgs e)
        {
            Module = Request.QueryString["Module"] + "";
            if (string.IsNullOrEmpty(Module))
            {
                Label1.CssClass = "label label-warning";
                Label1.Text = "Module parameter is required";
            }
            DocumentNo = Request.QueryString["DocumentNo"] + "";
            if (string.IsNullOrEmpty(DocumentNo))
            {
                Label1.CssClass = "label label-warning";
                Label1.Text = "DocumentNo parameter is required";
            }
            DocumentType = Request.QueryString["DocumentType"] + "";
            if (string.IsNullOrEmpty(DocumentType))
            {
                Label1.CssClass = "label label-warning";
                Label1.Text = "DocumentType parameter is required";
            }
            Description = Request.QueryString["Description"] + "";
            if (string.IsNullOrEmpty(Description))
            {
                Label1.CssClass = "label label-warning";
                Label1.Text = "Description parameter is required";
            }
            TableId = Request.QueryString["TableId"] + "";
        }
        protected async void Button1_Click(object sender, EventArgs e)
        {
            try
            {
                if (!fuImportImage.HasFile)
                {
                    Label1.CssClass = "label label-warning";
                    Label1.Text = "Kindly attach the document";
                    return;
                }
                else
                {
                    string fileExtension = System.IO.Path.GetExtension(fuImportImage.FileName).ToLower();
                    // Get the file name
                    string fileName = fuImportImage.FileName;
                    // Read the file into a byte array
                    byte[] fileBytes = fuImportImage.FileBytes;
                    // Convert the byte array to a Base64 string
                    string base64String = Convert.ToBase64String(fileBytes);
                    Module = Request.QueryString["Module"] + "";
                    DocumentNo = Request.QueryString["DocumentNo"] + "";
                    DocumentType = Request.QueryString["DocumentType"] + "";
                    Description = Request.QueryString["Description"] + "";
                    TableId = Request.QueryString["Description"] + "";
                    var client = new HttpClient();
                    var request = new HttpRequestMessage(HttpMethod.Post, "https://erpedmsappsev.court.go.ke:92/api/Upload");
                    var content = new StringContent("{\r\n\"FileBase64String\":\"" + base64String + "\",\r\n  \"FileName\": \"" + fileName + "\",\r\n  \"Module\":\"" + Module + "\",\r\n  \"DocumentNo\": \"" + DocumentNo + "\",\r\n  \"DocumentType\": \"" + DocumentType + "\",\r\n  \"Description\":\"" + Description + "\",\r\n   \"TableId\":\"" + TableId + "\"\r\n}\r\n", null, "application/json");
                    request.Content = content;
                    var response = await client.SendAsync(request);
                    response.EnsureSuccessStatusCode();
                    var res_content = await response.Content.ReadAsStringAsync();
                    Label1.CssClass = "label label-success";
                    Label1.Text = "File Uploaded";
                }
            }
            catch (Exception ex)
            {
                Label1.CssClass = "label label-warning";
                Label1.Text = ex.Message;
            }
        }
    }
}