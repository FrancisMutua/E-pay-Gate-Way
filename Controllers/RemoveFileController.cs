using Microsoft.SharePoint.Client;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;

namespace SharepointApp.Controllers
{
    public class RemoveFileController : ApiController
    {
        // POST api/<controller>
        public async Task<IHttpActionResult> PostAsync(JObject obj)
        {
            Helper.writeToFile("Calling1 ", "Remove.txt");
            try
            {
                string jsonData = "";
                try
                {
                    jsonData = Newtonsoft.Json.JsonConvert.SerializeObject(obj);
                    Helper.writeToFile(jsonData, "RemovejsonData.txt");
                }
                catch (Exception ex) { }
                DeletFileParams details = JsonConvert.DeserializeObject<DeletFileParams>(jsonData);
                string document_id = (details.document_Id + "").Trim().ToUpper();
                Helper.writeToFile(document_id, document_id+ "_RemoveFiledocument_id.txt");
                if (!string.IsNullOrEmpty(document_id))
                {
                    int id = Convert.ToInt32(document_id.Split('_')[1] + "");
                    string module = document_id.Split('_')[0] + "";
                    string library = Helper.getLibraryname(module);
                    Helper.writeToFile("id=" + id + " module=" + module + " library=" + library, document_id+"_RemoveFileParams.txt");
                    using (ClientContext clientContext = new ClientContext(Helper.siteurl))
                    {
                        // Assume that the web site has a library named "Other Documents".
                        List formLib = clientContext.Web.Lists.GetByTitle(library);
                        ListItem item = null;
                        Helper.writeToFile(id + "", document_id+"_FileID.txt");
                        item = formLib.GetItemById(id);
                        clientContext.Load(item);
                        if (item != null)
                        {
                            // Delete the item (file) from the library
                            item.DeleteObject();
                            // Commit the deletion to SharePoint
                            clientContext.ExecuteQuery();
                            Helper.writeToFile($"Item with ID {id} was deleted.", document_id+"_FileDeletionLog.txt");
                            return Ok(new
                            {
                                status_code = 0,
                                message = $"File Id {document_id} was deleted successfully",
                            });
                        }
                        else
                        {
                            Helper.writeToFile($"Item with ID {id} was not found.", document_id+ "_FileDeletionNotFound.txt");
                            return Ok(new
                            {
                                status_code = 1,
                                message = $"File with ID {document_id} was not found.",
                            });
                        }
                    }

                }
                else
                {
                    Helper.writeToFile($"Item with ID {document_id} was not found.", document_id + "_FileDeletionError.txt");
                    return Ok(new
                    {
                        status_code = 2,
                        message = "Parameter document_id is required",
                    });
                }
            }
            catch (Exception ex)
            {
                int code = 2;
                if(ex.Message.Contains("Item does not exist"))
                    code = 1;
                return Ok(new
                {
                    status_code = code,
                    message = ex.Message,
                });
            }
        }
    }
    public class DeletFileParams
    {
        public string document_Id { get; set; }
    }
}