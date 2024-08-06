using Microsoft.SharePoint.Client;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Threading.Tasks;
using System.Web.Http;
using static SharepointApp.Helper;

namespace SharepointApp.Controllers
{
    public class HRMDController : ApiController
    {
     
        string siteUrl = Helper.siteurl;
        string library = "Human Resource Management and Development";
        string contentTypeId = "0x0120D52000B12D2C12A9AC8446B7F5B2628E904DB8";//Employee
        // GET api/<controller>/5
        public async Task<IHttpActionResult> GetAsync(HRM details)
        {
            try
            {
                string doc_type = details.Document_x0020_Type;
                string bcno = details.BCNO;
                string documentSetId = details.Employee_x0020_No;
                string document_id = details.document_id;
                string base64String = "";
                Helper.writeToFile(doc_type+","+ bcno+","+ documentSetId+","+ document_id, "GetAsyncHRMD.txt");
                if (string.IsNullOrEmpty(doc_type))
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "Document Type is required",
                    });
                }
                if (string.IsNullOrEmpty(document_id))
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "Document Id is required",
                    });
                }
                if (string.IsNullOrEmpty(documentSetId))
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "Employee No is required",
                    });
                }

                using (ClientContext clientContext = new ClientContext(siteUrl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle(library);
                    ListItem item = null;
                    if (string.IsNullOrEmpty(document_id))
                    {
                        Helper.writeToFile("document_id is blank", "FileID.txt");
                        CamlQuery query = new CamlQuery();
                        query.ViewXml = $@"
                                <View>
                                    <Query>
                                        <Where>
                                            <And>
                                                <Eq>
                                                    <FieldRef Name='ContentTypeId' />
                                                    <Value Type='ContentTypeId'>{contentTypeId}</Value>
                                                </Eq>
                                                <And>
                                                    <Eq>
                                                        <FieldRef Name='FileDirRef' />
                                                        <Value Type='Text'>{library}/{documentSetId}</Value>
                                                    </Eq>
                                                    <Eq>
                                                        <FieldRef Name='BCNO' />
                                                        <Value Type='Text'>{bcno}</Value>
                                                    </Eq>
                                                </And>
                                            </And>
                                        </Where>
                                    </Query>
                                </View>";

                        ListItemCollection listItems = formLib.GetItems(query);
                        clientContext.Load(listItems);
                        FieldCollection fields = formLib.Fields;
                        clientContext.Load(fields);
                        if (listItems.Count > 0)
                        {
                            item = listItems[0];
                        }
                    }
                    else
                    {
                        int id = Convert.ToInt32(document_id.Replace("DOC-", "").Replace("-" + bcno, ""));
                        Helper.writeToFile(id + "", "FileID.txt");
                        item = formLib.GetItemById(id);
                        clientContext.Load(item);
                        FieldCollection fields = formLib.Fields;
                        clientContext.Load(fields);
                    }
                    // Get the document file
                    if (item != null)
                    {
                        Microsoft.SharePoint.Client.File file = item.File;
                        clientContext.Load(file);
                        clientContext.ExecuteQuery();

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
                        return Ok(new
                        {
                            status_code = 0,
                            message = "success",
                            FileBase64String = base64String,
                        });
                    }
                    else
                    {
                        return Ok(new
                        {
                            status_code = 1,
                            message = "Document could not be retrived",
                        });
                    }
                }
            }
            catch (Exception ex)
            {
                return Ok(new
                {
                    status_code = 1,
                    message = ex.Message,
                    document_id = "",
                });
            }
        }
        // POST api/<controller>
        public async Task<IHttpActionResult> PostAsync(HRM details)
        {
            try
            {
                string base64String = details.FileBase64String;
                // Convert Base64 string to byte array
                byte[] documentBytes = Convert.FromBase64String(base64String);
                if (documentBytes.Length <= 0)
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "Kindly attach a file!",
                    });
                }
                string documentid = "";
                bool flag = false;
                string doc_type = details.Document_x0020_Type;
                string filename = details.FileName;

                string staffNo = details.Employee_x0020_No;
                string F_Name = details.Employee_x0020_First_x0020_Name;
                string M_Name = details.Employee_x0020_Middle_x0020_Name;
                string L_Name = details.Employee_x0020_Last_x0020_Name;
                string BCNO = details.BCNO;


                //string fileToUpload = @"C:\StaffDocs\64372\General\C01529_CertOfGoodStanding.pdf";
                string s = "";
                // Set up the client context
                Microsoft.SharePoint.Client.ClientContext context = new Microsoft.SharePoint.Client.ClientContext(siteUrl);
                // Load the document library
                Microsoft.SharePoint.Client.List documentLibrary = context.Web.Lists.GetByTitle(library);
                context.Load(documentLibrary);
                context.ExecuteQuery();
                s = "2";
                // Check if the Document Set already exists
                Microsoft.SharePoint.Client.Folder rootFolder = documentLibrary.RootFolder;
                context.Load(rootFolder, f => f.ServerRelativeUrl, f => f.Folders);
                context.ExecuteQuery();
                s = "3";
                Microsoft.SharePoint.Client.Folder documentSetFolder = null;
                bool documentSetExists = false;

                foreach (Microsoft.SharePoint.Client.Folder folder in rootFolder.Folders)
                {
                    if (folder.Name == staffNo)
                    {
                        documentSetFolder = folder;
                        documentSetExists = true;
                        break;
                    }
                }
                s = "4";
                if (!documentSetExists)
                {
                    // Create the Document Set item
                    Microsoft.SharePoint.Client.ContentType documentSetContentType = context.Web.ContentTypes.GetById(contentTypeId);
                    context.Load(documentSetContentType);
                    context.ExecuteQuery();

                    Microsoft.SharePoint.Client.ListItemCreationInformation newItem = new Microsoft.SharePoint.Client.ListItemCreationInformation
                    {
                        UnderlyingObjectType = Microsoft.SharePoint.Client.FileSystemObjectType.Folder,
                        LeafName = staffNo
                    };
                    Microsoft.SharePoint.Client.ListItem documentSet = documentLibrary.AddItem(newItem);
                    documentSet["ContentTypeId"] = documentSetContentType.Id.ToString();

                    // Add metadata
                    documentSet["Employee_x0020_No"] = staffNo;
                    documentSet["Employee_x0020_First_x0020_Name"] = F_Name;
                    documentSet["Employee_x0020_Middle_x0020_Name"] = M_Name;
                    documentSet["Employee_x0020_Last_x0020_Name"] = L_Name;
                    documentSet.Update();
                    context.ExecuteQuery();
                    //  Console.WriteLine($"Document Set {documentSetName} created successfully.");
                }
                documentSetFolder = context.Web.GetFolderByServerRelativeUrl(rootFolder.ServerRelativeUrl + "/" + staffNo);
                context.Load(documentSetFolder);
                context.ExecuteQuery();

                s = "6";
                Microsoft.SharePoint.Client.FileCreationInformation newFile = new Microsoft.SharePoint.Client.FileCreationInformation();
                newFile.Overwrite = true;
                newFile.Url = filename;
                newFile.Overwrite = true;
                newFile.Content = documentBytes;
                s = "7";
                Microsoft.SharePoint.Client.File uploadFile = documentSetFolder.Files.Add(newFile);
                Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;
                item["BCNO"] = BCNO;
                item["Document_x0020_Type"] = doc_type;
                item.Update();
                context.Load(uploadFile);
                context.Load(item, i => i["ID"]);
                context.Load(uploadFile, f => f.ServerRelativeUrl);
                context.ExecuteQuery();
                documentid = "DOC-" + item["ID"] + "-" + BCNO;
                flag = true;
                //Console.WriteLine("Uploaded file: " + filePath);

                if (flag)
                {
                    return Ok(new
                    {
                        status_code = 0,
                        message = "document uploaded successfully",
                        document_id = documentid,
                    });
                }
                else
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "document not uploaded",
                        document_id = "",
                    });
                }
            }
            catch (Exception ex)
            {
                return Ok(new
                {
                    status_code = 1,
                    message = ex.Message,
                    document_id = "",
                });
            }
        }
    }
}