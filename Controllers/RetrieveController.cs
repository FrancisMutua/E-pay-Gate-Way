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
            try { document_id = (details.document_id + "").Trim().ToUpper(); } catch (Exception ex) { }
            try { module = details.Module.Trim(); } catch (Exception ex) { }
            try { doc_type = details.DocumentType; } catch (Exception ex) { }
            try { document_no = details.DocumentNo.Trim(); } catch (Exception ex) { }
            if (module.ToUpper().Equals("MEMO") &&string.IsNullOrEmpty(document_id))
            {
                document_id = "na";
                try { document_no = details.Ref_Id.Trim().ToUpper(); } catch (Exception ex) { }
                if (string.IsNullOrEmpty(document_id))
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "ref id is required",
                        document_id = "",
                    });
                }
            }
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
            Helper.writeToFile(document_id, module+"_document_id.txt");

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
                if (id == 0)
                {
                    if (details.Module.ToUpper().Trim().Equals("MEMO"))
                    {
                        module = details.Module;
                    }
                }
                library = Helper.getLibraryname(module);
                Helper.writeToFile(id + "," + module + "," + library, module+"_FileID.txt");
                if (id > 0)
                {
                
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
                            //Helper.writeToFile(base64String, "base64String.txt");
                        }
                    }
                }
                else
                {
                    if (module.ToUpper().Trim().Equals("MEMO"))
                    {
                        using (ClientContext clientContext = new ClientContext(SiteUrl))
                        {
                            List formLib = clientContext.Web.Lists.GetByTitle(library);

                            // Define the CAML query to retrieve the item by ref_id
                            CamlQuery query = new CamlQuery();
                            query.ViewXml = $@"
                            <View>
                                <Query>
                                    <Where>
                                        <Eq>
                                            <FieldRef Name='Ref_Id' />
                                            <Value Type='Text'>{document_no}</Value>
                                        </Eq>
                                    </Where>
                                </Query>
                                <RowLimit>10</RowLimit>
                            </View>";

                            ListItemCollection items = formLib.GetItems(query);
                            clientContext.Load(items);
                            FieldCollection fields = formLib.Fields;
                            clientContext.Load(fields);
                            clientContext.ExecuteQuery();

                            ListItem item = null;
                            if (items.Count > 0)
                            {
                                item = items[0];
                            }
                            /* item = formLib.GetItemById(id);
                             clientContext.Load(item);
                             FieldCollection fields = formLib.Fields;
                             clientContext.Load(fields);*/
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
                               // Helper.writeToFile(base64String, "base64String.txt");
                            }
                        }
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
                module = details.Module;
                doc_type = details.DocumentType;
                document_no = details.DocumentNo.Trim();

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
                if (id == 0)
                {
                    if (details.Module.ToUpper().Trim().Equals("MEMO"))
                    {
                        module = details.Module;
                    }
                }
                library = Helper.getLibraryname(module);
                Helper.writeToFile(id + "," + module + "," + library, "FileID.txt");
                if (id > 0)
                {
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
                           // Helper.writeToFile(base64String, "base64String.txt");
                        }
                    }
                }
                else
                {
                    if (module.ToUpper().Trim().Equals("MEMO"))
                    {
                        using (ClientContext clientContext = new ClientContext(SiteUrl))
                        {
                            List formLib = clientContext.Web.Lists.GetByTitle(library);

                            // Define the CAML query to retrieve the item by ref_id
                            CamlQuery query = new CamlQuery();
                            query.ViewXml = $@"
                            <View>
                                <Query>
                                    <Where>
                                        <Eq>
                                            <FieldRef Name='Ref_Id' />
                                            <Value Type='Text'>{document_no}</Value>
                                        </Eq>
                                    </Where>
                                </Query>
                                <RowLimit>10</RowLimit>
                            </View>";

                            ListItemCollection items = formLib.GetItems(query);
                            clientContext.Load(items);
                            FieldCollection fields = formLib.Fields;
                            clientContext.Load(fields);
                            clientContext.ExecuteQuery();

                            ListItem item = null;
                            if (items.Count > 0)
                            {
                                item = items[0];
                            }
                            /* item = formLib.GetItemById(id);
                             clientContext.Load(item);
                             FieldCollection fields = formLib.Fields;
                             clientContext.Load(fields);*/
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
                               // Helper.writeToFile(base64String, "base64String.txt");
                            }
                        }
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