using Microsoft.SharePoint.Client;
using System;
using System.Collections.Generic;
using System.Data;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using static SharepointApp.Helper;

namespace SharepointApp
{
    public class RetrieveDocumentController : ApiController
    {
        // GET api/<controller>
        public async Task<IHttpActionResult> PostAsync(QueryFileParams details)
        {
            try
            {
                string docNo = details.document_number;
                string SiteUrl = "http://greencom-svr020:2023/";
                using (ClientContext clientContext = new ClientContext(SiteUrl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle("E-Repository");

                    CamlQuery query = new CamlQuery();
                    query.ViewXml = @"<View> 
                                    <Query> 
                                        <Where> 
                                            <Eq> 
                                                <FieldRef Name='DocumentNo'/> 
                                                <Value Type='Text'>" + docNo + @"</Value>
                                            </Eq>
                                        </Where>
                                    </Query>
                                </View>";

                    ListItemCollection listItems = formLib.GetItems(query);
                    clientContext.Load(listItems,
                        items => items.Include(
                            item => item.File,
                            item => item["Title"],
                            item => item["ID"]));
                    clientContext.ExecuteQuery();

                    foreach (ListItem item in listItems)
                    {
                        // Get the document file
                        Microsoft.SharePoint.Client.File file = item.File;
                        clientContext.Load(file);
                        clientContext.ExecuteQuery();

                        // Download document bytes
                        FileInformation fileInfo = Microsoft.SharePoint.Client.File.OpenBinaryDirect(clientContext, file.ServerRelativeUrl);
                        var fileStream = fileInfo.Stream;
                        string downloadFolderPath = @"C:\StaffDocs";
                        // Read the stream into a byte array
                        using (MemoryStream memoryStream = new MemoryStream())
                        {
                            fileStream.CopyTo(memoryStream);
                            byte[] fileBytes = memoryStream.ToArray();

                            // Save bytes to a file on local drive
                            string fileName = file.Name;
                            string filePath = Path.Combine(downloadFolderPath, fileName);
                            System.IO.File.WriteAllBytes(filePath, fileBytes);
                            Helper.writeToFile($"File downloaded and saved: {filePath}", "RetrieveDocument.txt");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "RetrieveDocumentErr.txt");
            }

            return Ok(new
            {
                status_code = 1,
            });
        }
    }
}