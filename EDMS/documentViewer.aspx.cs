using Microsoft.SharePoint.Client;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Web;
using System.Web.UI;

namespace SharepointApp.EDMS
{
    public partial class documentViewer : System.Web.UI.Page
    {
        string document_id = "";
        string document_no = "";
        string module = "";
        string base64String = "";
        int id = 0;
        protected void Page_Load(object sender, EventArgs e)
        {
            try
            {
                document_id = HttpUtility.UrlDecode(Request.QueryString["document_id"]);
                document_no = HttpUtility.UrlDecode(Request.QueryString["document_no"]);
                module = HttpUtility.UrlDecode(Request.QueryString["module"]);
            }
            catch (Exception ex) { }
            Helper.writeToFile(document_id, "document_id.txt");
            try
            {
                if (document_id.Contains("DOC-"))
                    id = Convert.ToInt32(document_id.Split('-')[1] + "");
                else
                {
                    document_id = document_id.Replace(" ", "+");
                    Helper.writeToFile(document_id, "document_id2.txt");
                    document_id = Helper.DecryptNew(document_id);
                    id = Convert.ToInt32(document_id.Split('_')[1] + "");
                    module = document_id.Split('_')[0] + "";
                }
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "parametersDecriptErr.txt");
            }

            string library = Helper.getLibraryname(module);
            Helper.writeToFile(document_id + "," + module + "," + library, "document_idDecript.txt");
            try
            {
                using (ClientContext clientContext = new ClientContext(Helper.siteurl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle(library);
                    ListItem item = null;

                    Helper.writeToFile(id + "", "FileID.txt");
                    item = formLib.GetItemById(id);
                    clientContext.Load(item);
                    FieldCollection fields = formLib.Fields;
                    clientContext.Load(fields);
                    // Get the document file
                    if (item != null)
                    {
                        Microsoft.SharePoint.Client.File file = item.File;
                        clientContext.Load(file);
                        clientContext.ExecuteQuery();
                        string fileUrl = Helper.siteurl + file.ServerRelativeUrl;
                        Helper.writeToFile(fileUrl, "fileUrl.txt");

                        //This is a document viewer
                        //  document bytes
                        FileInformation fileInfo = Microsoft.SharePoint.Client.File.OpenBinaryDirect(clientContext, file.ServerRelativeUrl);
                        var fileStream = fileInfo.Stream;

                        // Read the stream into a byte array
                        using (System.IO.MemoryStream memoryStream = new System.IO.MemoryStream())
                        {
                            fileStream.CopyTo(memoryStream);
                            byte[] fileBytes = memoryStream.ToArray();
                            base64String = Convert.ToBase64String(fileBytes);
                        }
                        // Set the src attribute of the iframe
                        string file_ext = System.IO.Path.GetExtension(file.Name).ToLower();
                        string fileType = Helper.getFiletypes(file_ext); // Adjust file type as needed
                        Helper.writeToFile(fileType, "fileType.txt");
                        /*Iframe1.Src = fileUrl;
                        documentIframe.Attributes["src"] = $"data:{fileType};base64,{base64String}";*/
                        Helper.writeToFile(base64String, "base64String.txt");
                        if (!string.IsNullOrEmpty(base64String))
                        {
                            lbl_base64.InnerText = base64String;
                            lblMime.InnerText = fileType;
                        }
                        else
                        {
                            lblNoDoc.InnerText = "File Not Found";
                            //documentIframe.Visible = false;
                        }
                    }
                }

            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "RetrieveDocumentErr.txt");
            }
        }
  
    }
}