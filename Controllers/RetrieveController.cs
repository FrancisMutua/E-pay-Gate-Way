using Microsoft.SharePoint.Client;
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
    public class RetrieveController : ApiController
    {
        string document_no = "";
        string SiteUrl = Helper.siteurl;
        string library = "";
        string document_id = "";
        string doc_type = "";
        string module = "";
        string base64String = "";
        string mime = "";
        // POST api/<controller>
        public async Task<IHttpActionResult> PostAsync(MetaData details)
        {
            try
            {
                document_id = (details.document_id + "").Trim().ToUpper();
                doc_type = details.DocumentType;
                document_no = details.DocumentNo.Trim();
                module = details.Module;
            }
            catch (Exception ex) { }
            if (string.IsNullOrEmpty(document_id))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "document ID is required",
                    document_id = "",
                });
            }
            /* if (string.IsNullOrEmpty(module))
             {
                 return Ok(new
                 {
                     status_code = 1,
                     message = "Module code is required",
                     document_id = "",
                 });
             }
             if (string.IsNullOrEmpty(document_no))
             {
                 return Ok(new
                 {
                     status_code = 1,
                     message = "Document number is required",
                     document_id = "",
                 });
             }*/
            //------------------------------Begin Query Data-------------------------------
            Helper.writeToFile(document_id, "document_id.txt");

            try
            {
                int id = 0;
                try
                {
                    id = Convert.ToInt32(document_id.Replace("DOC-", "").Replace("-" + document_no, ""));
                }
                catch (Exception ex) { }
                //if this is Refund Voucher from CTS
                try
                {
                    if (id == 0 && document_id.Contains("_"))
                    {
                        id = Convert.ToInt32(document_id.Split('_')[1] + "");
                        module = (document_id.Split('_')[0] + "").Trim();
                    }
                }
                catch (Exception ex) { }
                library = Helper.getLibraryname(module);
                Helper.writeToFile(id + "," + module + "," + library, "FileID.txt");
                using (ClientContext clientContext = new ClientContext(SiteUrl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle(library);
                    ListItem item = null;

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
                        string file_ext = System.IO.Path.GetExtension(file.Name).ToLower();
                        mime = Helper.getFiletypes(file_ext);
                        // Download document bytes
                        FileInformation fileInfo = Microsoft.SharePoint.Client.File.OpenBinaryDirect(clientContext, file.ServerRelativeUrl);
                        var fileStream = fileInfo.Stream;
                        // Read the stream into a byte array
                        using (System.IO.MemoryStream memoryStream = new System.IO.MemoryStream())
                        {
                            fileStream.CopyTo(memoryStream);
                            byte[] fileBytes = memoryStream.ToArray();
                            base64String = Convert.ToBase64String(fileBytes);
                        }
                        Helper.writeToFile(base64String, "base64String.txt");
                    }
                }

            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "RetrieveDocumentErr.txt");
                return Ok(new
                {
                    status_code = 1,
                    message = ex.Message,
                    FileBase64String = base64String,
                    Mime = mime,
                });
            }

            //------------------------------End Query Datat-------------------------------



            //------------------------------Return Query Results-------------------------------
            if (!string.IsNullOrEmpty(base64String))
            {
                return Ok(new
                {
                    status_code = 0,
                    message = "success",
                    FileBase64String = base64String,
                    Mime = mime,
                });
            }
            else
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "Retrieval failed",
                    FileBase64String = base64String,
                    Mime = mime,
                });
            }
        }


        // GET api/<controller>
        public async Task<IHttpActionResult> GetAsync(MetaData details)
        {
            try
            {
                document_id = (details.document_id + "").Trim().ToUpper();
                doc_type = details.DocumentType;
                document_no = details.DocumentNo.Trim();
                module = details.Module;
            }
            catch (Exception ex) { }
            if (string.IsNullOrEmpty(document_id))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "document ID is required",
                    document_id = "",
                });
            }
            /* if (string.IsNullOrEmpty(module))
             {
                 return Ok(new
                 {
                     status_code = 1,
                     message = "Module code is required",
                     document_id = "",
                 });
             }
             if (string.IsNullOrEmpty(document_no))
             {
                 return Ok(new
                 {
                     status_code = 1,
                     message = "Document number is required",
                     document_id = "",
                 });
             }*/
            //------------------------------Begin Query Data-------------------------------
            Helper.writeToFile(document_id, "document_id.txt");

            try
            {
                int id = 0;
                try
                {
                    id = Convert.ToInt32(document_id.Replace("DOC-", "").Replace("-" + document_no, ""));
                }
                catch (Exception ex) { }
                //if this is Refund Voucher from CTS
                try
                {
                    if (id == 0 && document_id.Contains("_"))
                    {
                        id = Convert.ToInt32(document_id.Split('_')[1] + "");
                        module = (document_id.Split('_')[0] + "").Trim();
                    }
                }
                catch (Exception ex) { }
                library = Helper.getLibraryname(module);
                Helper.writeToFile(id + "," + module + "," + library, "FileID.txt");
                using (ClientContext clientContext = new ClientContext(SiteUrl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle(library);
                    ListItem item = null;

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
                        string file_ext = System.IO.Path.GetExtension(file.Name).ToLower();
                        mime = Helper.getFiletypes(file_ext);
                        // Download document bytes
                        FileInformation fileInfo = Microsoft.SharePoint.Client.File.OpenBinaryDirect(clientContext, file.ServerRelativeUrl);
                        var fileStream = fileInfo.Stream;
                        // Read the stream into a byte array
                        using (System.IO.MemoryStream memoryStream = new System.IO.MemoryStream())
                        {
                            fileStream.CopyTo(memoryStream);
                            byte[] fileBytes = memoryStream.ToArray();
                            base64String = Convert.ToBase64String(fileBytes);
                        }
                        Helper.writeToFile(base64String, "base64String.txt");
                    }
                }

            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "RetrieveDocumentErr.txt");
                return Ok(new
                {
                    status_code = 1,
                    message = ex.Message,
                    FileBase64String = base64String,
                    Mime = mime,
                });
            }

            //------------------------------End Query Datat-------------------------------



            //------------------------------Return Query Results-------------------------------
            if (!string.IsNullOrEmpty(base64String))
            {
                return Ok(new
                {
                    status_code = 0,
                    message = "success",
                    FileBase64String = base64String,
                    Mime = mime,
                });
            }
            else
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "Retrieval failed",
                    FileBase64String = base64String,
                    Mime = mime,
                });
            }
        }
    }
}