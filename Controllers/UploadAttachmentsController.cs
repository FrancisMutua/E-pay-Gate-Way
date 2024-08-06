using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using static SharepointApp.Helper;

namespace SharepointApp.Controllers
{
    public class UploadAttachmentsController : ApiController
    {
        // POST api/<controller>
        public async Task<IHttpActionResult> PostAsync(FileDetails details)
        {
            try
            {
                string document_number = details.document_number;
                //  string file_extension = details.file_extension;
                //  string docment_type = details.docment_type;
                string description = details.description;
                string filename = details.filename;
                byte[] documentBytes = details.FileBytes;
                string SiteUrl = Helper.siteurl;
                string library = "E-Repository";
                Helper.writeToFile(description + "," + filename + "," + documentBytes.Length + "," + document_number, "UploadAttachmentsParams.txt");
                using (Microsoft.SharePoint.Client.ClientContext client = new Microsoft.SharePoint.Client.ClientContext(SiteUrl))
                {
                    var formLib = client.Web.Lists.GetByTitle(library);
                    client.Load(formLib.RootFolder);
                    client.ExecuteQuery();
                    Microsoft.SharePoint.Client.FileCreationInformation fileCreationInfo = new Microsoft.SharePoint.Client.FileCreationInformation();
                    fileCreationInfo.Url = filename;
                    fileCreationInfo.Overwrite = true;
                    fileCreationInfo.Content = documentBytes;
                    Microsoft.SharePoint.Client.File uploadFile = formLib.RootFolder.Files.Add(fileCreationInfo);
                    Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;
                    item["DocumentNo"] = document_number;
                    item["Description0"] = description;
                    item.Update();
                    client.Load(uploadFile);
                    client.ExecuteQuery();
                    Helper.writeToFile("Uplaoded", "UploadAttachments.txt");
                }
                return Ok(new
                {
                    status_code = 0,
                    message = "upload successfull",
                });
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "UploadAttachmentsErr.txt");
                return Ok(new
                {
                    status_code = 1,
                    message = ex.Message,
                });
            }
        }
    }
}