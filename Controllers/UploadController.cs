using Newtonsoft.Json;
using Newtonsoft.Json.Linq;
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
    public class UploadController : ApiController
    {
        string document_no = "";
        string SiteUrl = Helper.siteurl;
        string library = "";
        string description = "";
        string Doc_ViewUrl = Helper.Doc_ViewUrl;
        string tableId = "";
        string module = "";
        string docNo = "";
        bool savedInBC = false;
        // POST api/<controller>
        public async Task<IHttpActionResult> PostAsync([FromBody] MetaData details)
        {
            try
            {
                document_no = details.DocumentNo.Trim();
                docNo = document_no.Replace("/", "_").Replace("-", "_").Replace(" ", "_");
            }
            catch (Exception ex) { }

            try
            {
                module = (details.Module + "").ToUpper();
                Helper.writeToFile("module= " + module, "Upload.txt");
            }
            catch (Exception ex) { }
            if (module.Equals("MEMO"))
                document_no = details.Ref_Id.Trim().ToUpper();
            Helper.writeToFile("Calling1 ", docNo + "_Upload.txt");
            string jsonData = "";
            try
            {
                jsonData = JsonConvert.SerializeObject(details);
                dynamic payload = JsonConvert.DeserializeObject(jsonData);
                payload.FileBase64String = "";
                // Serialize back to JSON string
                string updatedJsonPayload = JsonConvert.SerializeObject(payload, Formatting.None);
                Helper.writeToFile(updatedJsonPayload, docNo + "_UploadjsonData.txt");
            }
            catch (Exception ex) { }


            string documentid = ""; string BCNO = "";
            string doc_type = ""; string filename = "";
            string base64String = "";
            string url = "";
            string parameters = "";
            string subject = "";
            string refno = "";

            try
            {
                base64String = details.FileBase64String;
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "base64StringErr.txt");
            }
            Helper.writeToFile("Calling2 ", docNo + "_Upload.txt");
            if (string.IsNullOrEmpty(base64String))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "Kindly attach a file!",
                });
            }
            Helper.writeToFile("Calling3 ", "Upload.txt");
            byte[] documentBytes = null;
            try
            {
                documentBytes = details.FileContent;
            }
            catch (Exception ex) { };
            try
            {
                if (documentBytes == null)
                    documentBytes = Convert.FromBase64String(base64String);
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "FromBase64StringERR.txt");
            }
            if (documentBytes == null)
            {
                Helper.writeToFile("Null", "NulldocumentBytes.txt");
                return InternalServerError();
            }
            try
            {
                tableId = details.TableId;
            }
            catch (Exception ex) { }
            if (module.Equals("MEMO") || module.Equals("LBS"))
                tableId = "212";
            if (string.IsNullOrEmpty(tableId))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "Table Id is required!",
                });
            }
            Helper.writeToFile("Calling4 ", docNo + "_Upload.txt");
            try
            {
                doc_type = details.DocumentType.Trim().ToUpper();
            }
            catch (Exception ex) { }
            try
            {
                filename = details.FileName;
            }
            catch (Exception ex) { }
            string extension = "";

            Helper.writeToFile("Calling5 ", docNo + "_Upload.txt");
            try { extension = System.IO.Path.GetExtension(filename); } catch (Exception ex) { }
            string newfilename = filename.Replace(extension, "");
            filename = module + "_" + newfilename + "_" + document_no.Replace("/", "-").Replace("\\", "-") + "" + extension;
            description = details.Description;
            library = Helper.getLibraryname(module);
            Helper.writeToFile("module=" + module + " library=" + library + ",ext=" + extension + ",docNo=" + document_no + ",filename=" + filename, docNo + "_library1.txt");
            if (string.IsNullOrEmpty(extension))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "Correct file name with extension e.g test.pdf is required",
                    document_id = "",
                });
            }

            if (string.IsNullOrEmpty(document_no))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "document number is required",
                    document_id = "",
                });
            }
            if (string.IsNullOrEmpty(module))
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "Module code is required",
                    document_id = "",
                });
            }
            Helper.writeToFile("module=" + module + " library=" + library, docNo + "_library2.txt");
            //------------------------------Begin Budget Management and Accounting-------------------------------
            if (module.Equals("BMA"))
            {
                library = "Budget Management and Accounting";
                try
                {
                    Helper.writeToFile(documentBytes.Length + "", "BMADocBytes.txt");
                    //  Helper.writeToFile(description + "," + filename + "," + documentBytes.Length + "," + document_number, "UploadAttachmentsParams.txt");
                    using (Microsoft.SharePoint.Client.ClientContext client = new Microsoft.SharePoint.Client.ClientContext(SiteUrl))
                    {
                        var formLib = client.Web.Lists.GetByTitle(library);
                        client.Load(formLib.RootFolder);
                        client.ExecuteQuery();


                        // Stream creation from documentBytes
                        /*using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                         {
                             string fileUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                             Microsoft.SharePoint.Client.File.SaveBinaryDirect(client, fileUrl, stream, true); // true for overwriting the file
                         }

   
                         // Now get the uploaded file and update its metadata
                         string fileRelativeUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                         Microsoft.SharePoint.Client.File uploadFile = client.Web.GetFileByServerRelativeUrl(fileRelativeUrl);
                         client.Load(uploadFile);
                         client.ExecuteQuery();*/



                        /* Microsoft.SharePoint.Client.FileCreationInformation fileCreationInfo = new Microsoft.SharePoint.Client.FileCreationInformation();
                         fileCreationInfo.Url = filename;
                         fileCreationInfo.Overwrite = true;
                         fileCreationInfo.Content = documentBytes;
                         Microsoft.SharePoint.Client.File uploadFile = formLib.RootFolder.Files.Add(fileCreationInfo);*/



                        // Stream creation from documentBytes
                        using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                        {
                            string fileUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                            Microsoft.SharePoint.Client.File.SaveBinaryDirect(client, fileUrl, stream, true); // true for overwriting the file
                        }

                        // Now get the uploaded file and update its metadata
                        string fileRelativeUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                        Microsoft.SharePoint.Client.File uploadFile = client.Web.GetFileByServerRelativeUrl(fileRelativeUrl);
                        client.Load(uploadFile);
                        client.ExecuteQuery();


                        Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;
                        //Clean doc types
                        if (doc_type.Equals("INVOICE"))
                            doc_type = "Invoice";
                        if (doc_type.Equals("VOUCHER"))
                            doc_type = "Voucher";
                        if (doc_type.Equals("RECEIPT"))
                            doc_type = "Receipt";
                        if (doc_type.Equals("DEPOSIT CASHBOOK"))
                            doc_type = "Deposit Cashbook";
                        if (doc_type.Equals("BANK RECONCILIATION"))
                            doc_type = "Bank Reconciliation";
                        if (doc_type.Equals("ID NO"))
                            doc_type = "Id No";
                        if (doc_type.Equals("ID NO"))
                            doc_type = "Id No";
                        if (doc_type.Equals("REVENUE_RECEIPTS"))
                            doc_type = "Revenue_Receipts";
                        if (doc_type.Equals("DEPOSIT_RECEIPTS"))
                            doc_type = "Deposit_Receipts";
                        if (doc_type.Equals("RECURRENT_RECEIPTS"))
                            doc_type = "Recurrent_Receipts";
                        if (doc_type.Equals("DEVELOPMENT_RECEIPTS"))
                            doc_type = "Development_Receipts";
                        if (doc_type.Equals("AIEs"))
                            doc_type = "AIES";

                        item["Document_x0020_Type"] = doc_type;
                        BCNO = document_no.Replace("/", "-");
                        item["Invoice_x0020_No"] = "n/a";
                        item["PV_x0020_No"] = "n/a";
                        item["Receipt_x0020_No"] = "n/a";
                        item["AIENo"] = "n/a";
                        item["CashbookNo"] = "n/a";
                        item["BankRecNo"] = "n/a";
                        if (doc_type.Equals("Invoice"))
                        {
                            item["Invoice_x0020_No"] = document_no;
                        }
                        if (doc_type.Equals("Voucher"))
                        {
                            item["PV_x0020_No"] = document_no;
                        }
                        if (doc_type.Equals("Receipt"))
                        {
                            item["Receipt_x0020_No"] = document_no;
                            //item["Receipt_x0020_Type"] = Receipt_x0020_Type;
                        }
                        if (doc_type.Equals("Deposit Cashbook"))
                        {
                            item["CashbookNo"] = document_no;
                        }
                        if (doc_type.Equals("Bank Reconciliation"))
                        {
                            item["BankRecNo"] = document_no;
                        }
                        if (doc_type.Equals("AIEs"))
                        {
                            item["AIENo"] = document_no;
                        }
                        item["BCNO"] = document_no;
                        item.Update();
                        client.Load(uploadFile);
                        client.Load(item, i => i["ID"]);
                        client.ExecuteQuery();
                        // Check if the file is checked out and check it in
                        if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                        {
                            uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                            client.ExecuteQuery();
                        }

                        // Handle versioning (if necessary)
                        if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                        {
                            uploadFile.Publish("Publishing file after upload");
                            client.ExecuteQuery();
                        }

                        documentid = module + "_" + item["ID"] + "";
                        Helper.writeToFile("Uplaoded documentid=" + documentid, docNo + "_UploadAttachments2.txt");
                        parameters = "document_id=" + Helper.EncryptNew(documentid);
                        // url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=" + module;
                        //Helper.writeToFile("url=" + url, "url.txt");

                    }
                }
                catch (Exception ex)
                {
                    Helper.writeToFile(ex.Message, "BMAUploadErr.txt");
                    return Ok(new
                    {
                        status_code = 1,
                        message = ex.Message,
                        document_id = "",
                    });
                }
            }
            //------------------------------End Budget Management and Accounting-------------------------------


            //------------------------------Begin Human Resource Management and Development-------------------------------

            if (module.Equals("HRMD"))
            {
                string contentTypeId = "0x0120D52000B12D2C12A9AC8446B7F5B2628E904DB8";//Employee
                string s = "";
                try
                {
                    bool flag = false;
                    string staffNo = details.StaffNo;
                    string F_Name = details.Employee_First_Name;
                    string M_Name = details.Employee_Middle_Name;
                    string L_Name = details.Employee_Last_Name;
                    BCNO = document_no.Replace("/", "-");

                    if (string.IsNullOrEmpty(staffNo))
                        staffNo = "HR001";
                    //string fileToUpload = @"C:\StaffDocs\64372\General\C01529_CertOfGoodStanding.pdf";

                    // Set up the client context
                    Microsoft.SharePoint.Client.ClientContext context = new Microsoft.SharePoint.Client.ClientContext(SiteUrl);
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
                        documentSet["Employee_x0020_First_x0020_Name"] = F_Name + "";
                        documentSet["Employee_x0020_Middle_x0020_Name"] = M_Name + "";
                        documentSet["Employee_x0020_Last_x0020_Name"] = L_Name + "";
                        documentSet.Update();
                        context.ExecuteQuery();
                        //  Console.WriteLine($"Document Set {documentSetName} created successfully.");
                    }
                    documentSetFolder = context.Web.GetFolderByServerRelativeUrl(rootFolder.ServerRelativeUrl + "/" + staffNo);
                    context.Load(documentSetFolder);
                    context.ExecuteQuery();

                    s = "6";
                    /* Microsoft.SharePoint.Client.FileCreationInformation newFile = new Microsoft.SharePoint.Client.FileCreationInformation();
                     newFile.Overwrite = true;
                     newFile.Url = filename;
                     newFile.Content = documentBytes;

                     s = "7";
                     Microsoft.SharePoint.Client.File uploadFile = documentSetFolder.Files.Add(newFile);
                     Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;*/

                    // Create MemoryStream from documentBytes
                    using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                    {
                        string fileUrl = documentSetFolder.ServerRelativeUrl + "/" + filename;

                        // Upload the file directly using SaveBinaryDirect
                        Microsoft.SharePoint.Client.File.SaveBinaryDirect(context, fileUrl, stream, true); // true for overwriting the file
                    }

                    // Get the uploaded file to update its metadata
                    Microsoft.SharePoint.Client.File uploadFile = context.Web.GetFileByServerRelativeUrl(documentSetFolder.ServerRelativeUrl + "/" + filename);
                    context.Load(uploadFile);
                    context.ExecuteQuery();

                    // Update the metadata
                    Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;

                    item["BCNO"] = document_no;
                    item["Document_x0020_Type"] = doc_type;
                    item.Update();
                    context.Load(uploadFile);
                    context.Load(item, i => i["ID"]);
                    context.Load(uploadFile, f => f.ServerRelativeUrl);
                    context.ExecuteQuery();
                    // Check if the file is checked out and check it in
                    if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                    {
                        uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                        context.ExecuteQuery();
                    }

                    // Handle versioning (if necessary)
                    if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                    {
                        uploadFile.Publish("Publishing file after upload");
                        context.ExecuteQuery();
                    }
                    documentid = module + "_" + item["ID"] + "";
                    flag = true;
                    parameters = "document_id=" + Helper.EncryptNew(documentid);
                    // url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=" + module;

                    /* if (flag)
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
                     }*/
                }
                catch (Exception ex)
                {
                    Helper.writeToFile("Module=" + module + " s=" + s + " Err=" + ex.Message, document_no + "_HRMDErr.txt");
                    return Ok(new
                    {
                        status_code = 1,
                        message = ex.Message,
                        document_id = "",
                    });
                }
            }
            //------------------------------End Human Resource Management and Development-------------------------------


            //------------------------------Begin Supply Chain Management-------------------------------
            if (module.Equals("SCM") || module.Equals("AGRC") || module.Equals("PJM") || module.Equals("CRM") || module.Equals("FNC"))
            {
                string contentTypeId = "0x0120D520003C9726DF0300EC4BA57EF7E0F5ABF8E2";//Document Set
                string s = "";
                try
                {
                    bool flag = false;
                    BCNO = document_no.Replace("/", "-");


                    // Set up the client context
                    Microsoft.SharePoint.Client.ClientContext context = new Microsoft.SharePoint.Client.ClientContext(SiteUrl);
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
                        if (folder.Name == BCNO)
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
                            LeafName = BCNO
                        };
                        s = "4_1";
                        Microsoft.SharePoint.Client.ListItem documentSet = documentLibrary.AddItem(newItem);
                        documentSet["ContentTypeId"] = documentSetContentType.Id.ToString();
                        s = "4_2";
                        // Add metadata
                        // Add metadata
                        //documentSet["BCNO"] = BCNO;
                        //documentSet["Title"] = BCNO;
                        documentSet.Update();
                        context.ExecuteQuery();
                        s = "5";
                        //  Console.WriteLine($"Document Set {documentSetName} created successfully.");
                    }
                    documentSetFolder = context.Web.GetFolderByServerRelativeUrl(rootFolder.ServerRelativeUrl + "/" + BCNO);
                    context.Load(documentSetFolder);
                    context.ExecuteQuery();

                    s = "6";
                    /* Microsoft.SharePoint.Client.FileCreationInformation newFile = new Microsoft.SharePoint.Client.FileCreationInformation();
                     newFile.Overwrite = true;
                     newFile.Url = filename;
                     newFile.Content = documentBytes;
                     s = "7";
                     Microsoft.SharePoint.Client.File uploadFile = documentSetFolder.Files.Add(newFile);
                     Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;*/

                    // Create MemoryStream from documentBytes
                    using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                    {
                        string fileUrl = documentSetFolder.ServerRelativeUrl + "/" + filename;

                        // Upload the file directly using SaveBinaryDirect
                        Microsoft.SharePoint.Client.File.SaveBinaryDirect(context, fileUrl, stream, true); // true for overwriting the file
                    }

                    // Get the uploaded file to update its metadata
                    Microsoft.SharePoint.Client.File uploadFile = context.Web.GetFileByServerRelativeUrl(documentSetFolder.ServerRelativeUrl + "/" + filename);
                    context.Load(uploadFile);
                    context.ExecuteQuery();

                    // Update the metadata
                    Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;

                    item["BCNO"] = document_no;
                    item["Document_x0020_Type"] = doc_type;
                    item["Description0"] = details.Description + "";
                    s = "8";
                    item.Update();
                    context.Load(uploadFile);
                    context.Load(item, i => i["ID"]);
                    context.Load(uploadFile, f => f.ServerRelativeUrl);
                    context.ExecuteQuery();

                    // Check if the file is checked out and check it in
                    if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                    {
                        uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                        context.ExecuteQuery();
                    }

                    // Handle versioning (if necessary)
                    if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                    {
                        uploadFile.Publish("Publishing file after upload");
                        context.ExecuteQuery();
                    }

                    documentid = module + "_" + item["ID"] + "";
                    Helper.writeToFile("Uplaoded documentid=" + documentid, docNo + "_UploadAttachments2.txt");
                    parameters = "document_id=" + Helper.EncryptNew(documentid);
                    //url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=" + module;
                    flag = true;
                    //------------------------------Save View Link-------------------------------

                    //Console.WriteLine("Uploaded file: " + filePath);
                    s = "9";
                }
                catch (Exception ex)
                {
                    Helper.writeToFile(ex.Message, docNo + "_" + module + "ERR.txt");
                    return Ok(new
                    {
                        status_code = 1,
                        message = "S=" + s + " Err=" + ex.Message,
                        document_id = "",
                    });
                }

            }
            if (module.Equals("PAYMENT_FILE"))
            {
                library = "Payment Files";
                try
                {
                    Helper.writeToFile(documentBytes.Length + "", "Payment_FileDocBytes.txt");
                    //  Helper.writeToFile(description + "," + filename + "," + documentBytes.Length + "," + document_number, "UploadAttachmentsParams.txt");
                    using (Microsoft.SharePoint.Client.ClientContext client = new Microsoft.SharePoint.Client.ClientContext(SiteUrl))
                    {
                        var formLib = client.Web.Lists.GetByTitle(library);
                        client.Load(formLib.RootFolder);
                        client.ExecuteQuery();

                        // Stream creation from documentBytes
                        using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                        {
                            string fileUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                            Microsoft.SharePoint.Client.File.SaveBinaryDirect(client, fileUrl, stream, true); // true for overwriting the file
                        }

                        // Now get the uploaded file and update its metadata
                        string fileRelativeUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                        Microsoft.SharePoint.Client.File uploadFile = client.Web.GetFileByServerRelativeUrl(fileRelativeUrl);
                        client.Load(uploadFile);
                        client.ExecuteQuery();


                        Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;

                        item["Document_x0020_Type"] = doc_type;
                        item["Description0"] = description;
                        item["BCNO"] = document_no;
                        item.Update();
                        client.Load(uploadFile);
                        client.Load(item, i => i["ID"]);
                        client.ExecuteQuery();
                        // Check if the file is checked out and check it in
                        if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                        {
                            uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                            client.ExecuteQuery();
                        }

                        // Handle versioning (if necessary)
                        if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                        {
                            uploadFile.Publish("Publishing file after upload");
                            client.ExecuteQuery();
                        }

                        documentid = module + "_" + item["ID"] + "";
                        Helper.writeToFile("Uplaoded documentid=" + documentid, "UploadAttachments2.txt");
                        parameters = "document_id=" + Helper.EncryptNew(documentid);
                        // url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=" + module;
                        //Helper.writeToFile("url=" + url, "url.txt");

                    }
                }
                catch (Exception ex)
                {
                    Helper.writeToFile(ex.Message, "Payment_FileUploadErr.txt");
                    return Ok(new
                    {
                        status_code = 1,
                        message = ex.Message,
                        document_id = "",
                    });
                }
            }
            if (module.Equals("MEMO"))
            {
                library = "Internal Memo";
                try
                {
                    subject = details.Subject;
                }
                catch (Exception ex)
                {
                }
                if (string.IsNullOrEmpty(subject))
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "subject is required!",
                    });
                }
                try
                {
                    refno = details.Ref_No;
                }
                catch (Exception ex)
                {
                }
                if (string.IsNullOrEmpty(refno))
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "ref_no is required!",
                    });
                }
                try
                {
                    Helper.writeToFile(documentBytes.Length + "", "MEMO_FileDocBytes.txt");
                    //  Helper.writeToFile(description + "," + filename + "," + documentBytes.Length + "," + document_number, "UploadAttachmentsParams.txt");
                    using (Microsoft.SharePoint.Client.ClientContext client = new Microsoft.SharePoint.Client.ClientContext(SiteUrl))
                    {
                        var formLib = client.Web.Lists.GetByTitle(library);
                        client.Load(formLib.RootFolder);
                        client.ExecuteQuery();

                        // Stream creation from documentBytes
                        using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                        {
                            string fileUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                            Microsoft.SharePoint.Client.File.SaveBinaryDirect(client, fileUrl, stream, true); // true for overwriting the file
                        }

                        // Now get the uploaded file and update its metadata
                        string fileRelativeUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                        Microsoft.SharePoint.Client.File uploadFile = client.Web.GetFileByServerRelativeUrl(fileRelativeUrl);
                        client.Load(uploadFile);
                        client.ExecuteQuery();


                        Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;

                        item["Subject"] = subject;
                        item["Ref_Id"] = document_no.ToUpper();
                        item["Ref_No"] = refno;
                        item.Update();
                        client.Load(uploadFile);
                        client.Load(item, i => i["ID"]);
                        client.ExecuteQuery();
                        // Check if the file is checked out and check it in
                        if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                        {
                            uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                            client.ExecuteQuery();
                        }

                        // Handle versioning (if necessary)
                        if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                        {
                            uploadFile.Publish("Publishing file after upload");
                            client.ExecuteQuery();
                        }

                        documentid = module + "_" + item["ID"] + "";
                        Helper.writeToFile("Uplaoded documentid=" + documentid, "UploadAttachments2.txt");
                        parameters = "document_id=" + Helper.EncryptNew(documentid);
                        // url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=" + module;
                        //Helper.writeToFile("url=" + url, "url.txt");

                    }
                }
                catch (Exception ex)
                {
                    Helper.writeToFile(ex.Message, "Payment_FileUploadErr.txt");
                    return Ok(new
                    {
                        status_code = 1,
                        message = ex.Message,
                        document_id = "",
                    });
                }
            }
            if (module.Equals("LBS"))
            {
                library = "CTS Library Service";
                try
                {
                    Helper.writeToFile(documentBytes.Length + "", "LBS_FileDocBytes.txt");
                    //  Helper.writeToFile(description + "," + filename + "," + documentBytes.Length + "," + document_number, "UploadAttachmentsParams.txt");
                    using (Microsoft.SharePoint.Client.ClientContext client = new Microsoft.SharePoint.Client.ClientContext(SiteUrl))
                    {
                        var formLib = client.Web.Lists.GetByTitle(library);
                        client.Load(formLib.RootFolder);
                        client.ExecuteQuery();

                        // Stream creation from documentBytes
                        using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                        {
                            string fileUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                            Microsoft.SharePoint.Client.File.SaveBinaryDirect(client, fileUrl, stream, true); // true for overwriting the file
                        }

                        // Now get the uploaded file and update its metadata
                        string fileRelativeUrl = formLib.RootFolder.ServerRelativeUrl + "/" + filename;
                        Microsoft.SharePoint.Client.File uploadFile = client.Web.GetFileByServerRelativeUrl(fileRelativeUrl);
                        client.Load(uploadFile);
                        client.ExecuteQuery();


                        Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;

                        item["Document_x0020_Type"] = doc_type;
                        item["Description0"] = description;
                        item["BCNO"] = document_no;
                        item.Update();
                        client.Load(uploadFile);
                        client.Load(item, i => i["ID"]);
                        client.ExecuteQuery();
                        // Check if the file is checked out and check it in
                        if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                        {
                            uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                            client.ExecuteQuery();
                        }

                        // Handle versioning (if necessary)
                        if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                        {
                            uploadFile.Publish("Publishing file after upload");
                            client.ExecuteQuery();
                        }

                        documentid = module + "_" + item["ID"] + "";
                        Helper.writeToFile("Uplaoded documentid=" + documentid, "UploadAttachmentsLBS.txt");
                        parameters = "document_id=" + Helper.EncryptNew(documentid);
                        // url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=" + module;
                        //Helper.writeToFile("url=" + url, "url.txt");

                    }
                }
                catch (Exception ex)
                {
                    Helper.writeToFile(ex.Message, "Payment_FileUploadErr.txt");
                    return Ok(new
                    {
                        status_code = 1,
                        message = ex.Message,
                        document_id = "",
                    });
                }
            }
            url = Doc_ViewUrl + parameters;
            //------------------------------Save View Link-------------------------------
            if (!string.IsNullOrEmpty(documentid))
                try { savedInBC = Helper.saveAttachment(document_no, url, documentid, library, filename, tableId,"", description); } catch (Exception ex) { Helper.writeToFile(ex.Message, docNo + "_saveAttachmentErr.txt"); }

            if (module.Equals("EPM") || module.Equals("ERM"))//E-Procurement
            {
                string contentTypeId = "0x0120D520003C9726DF0300EC4BA57EF7E0F5ABF8E2";//Document Set "Attachments"

                string s = "";

                try
                {
                    bool flag = false;
                    BCNO = document_no;
                    string docsetname = BCNO;
                    if (module.Equals("EPM"))
                        docsetname = (details.VendorNo + "").Trim();
                    // Set up the client context
                    Microsoft.SharePoint.Client.ClientContext context = new Microsoft.SharePoint.Client.ClientContext(SiteUrl);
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
                        if (folder.Name == docsetname)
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
                            LeafName = docsetname
                        };
                        s = "4_1";
                        Microsoft.SharePoint.Client.ListItem documentSet = documentLibrary.AddItem(newItem);
                        documentSet["ContentTypeId"] = documentSetContentType.Id.ToString();
                        s = "4_2";
                        // Add metadata
                        //documentSet["BCNO"] = BCNO;
                        //documentSet["Title"] = BCNO;
                        documentSet.Update();
                        context.ExecuteQuery();
                        s = "5";
                        //  Console.WriteLine($"Document Set {documentSetName} created successfully.");
                    }
                    documentSetFolder = context.Web.GetFolderByServerRelativeUrl(rootFolder.ServerRelativeUrl + "/" + docsetname);
                    context.Load(documentSetFolder);
                    context.ExecuteQuery();

                    s = "6";
                    /* Microsoft.SharePoint.Client.FileCreationInformation newFile = new Microsoft.SharePoint.Client.FileCreationInformation();
                     newFile.Overwrite = true;
                     newFile.Url = filename;
                     newFile.Content = documentBytes;
                     s = "7";
                     Microsoft.SharePoint.Client.File uploadFile = documentSetFolder.Files.Add(newFile);
                     Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;*/

                    // Create MemoryStream from documentBytes
                    using (System.IO.MemoryStream stream = new System.IO.MemoryStream(documentBytes))
                    {
                        string fileUrl = documentSetFolder.ServerRelativeUrl + "/" + filename;

                        // Upload the file directly using SaveBinaryDirect
                        Microsoft.SharePoint.Client.File.SaveBinaryDirect(context, fileUrl, stream, true); // true for overwriting the file
                    }

                    // Get the uploaded file to update its metadata
                    Microsoft.SharePoint.Client.File uploadFile = context.Web.GetFileByServerRelativeUrl(documentSetFolder.ServerRelativeUrl + "/" + filename);
                    context.Load(uploadFile);
                    context.ExecuteQuery();

                    // Update the metadata
                    Microsoft.SharePoint.Client.ListItem item = uploadFile.ListItemAllFields;

                    Helper.writeToFile(BCNO + "," + docsetname, "BCNO.txt");
                    item["BCNO"] = BCNO;
                    item["Document_x0020_Type"] = doc_type;
                    item["FileName"] = filename;
                    item["Description0"] = description;
                    if (module.Equals("EPM"))
                        item["VendorNo"] = (details.VendorNo + "").Trim();
                    s = "8";
                    item.Update(); s = "8_1";
                    context.Load(uploadFile); s = "8_2";
                    context.Load(item, i => i["ID"]); s = "8_3";
                    context.Load(uploadFile, f => f.ServerRelativeUrl); s = "8_4";
                    context.ExecuteQuery(); s = "8_5";

                    // Check if the file is checked out and check it in
                    if (uploadFile.CheckOutType != Microsoft.SharePoint.Client.CheckOutType.None)
                    {
                        uploadFile.CheckIn("Checking in file after upload", Microsoft.SharePoint.Client.CheckinType.MajorCheckIn);
                        context.ExecuteQuery();
                    }

                    // Handle versioning (if necessary)
                    if (uploadFile.Level == Microsoft.SharePoint.Client.FileLevel.Draft)
                    {
                        uploadFile.Publish("Publishing file after upload");
                        context.ExecuteQuery();
                    }

                    documentid = module + "_" + item["ID"];
                    flag = true;

                    parameters = "document_id=" + Helper.EncryptNew(documentid);
                    url = Doc_ViewUrl + parameters;
                    if (!string.IsNullOrEmpty(documentid))
                        try { savedInBC = Helper.saveAttachment(document_no, url, documentid, description, details.VendorNo, tableId,"", description); } catch (Exception ex) { Helper.writeToFile(ex.Message, docNo + "_saveAttachmentErr.txt"); }

                    //Console.WriteLine("Uploaded file: " + filePath);
                    s = "9";
                }
                catch (Exception ex)
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "S=" + s + " Err=" + ex.Message,
                        document_id = "",
                    });
                }

            }



            if (!string.IsNullOrEmpty(documentid))
                Helper.updateDocumentId(library, documentid, module);
            //------------------------------Return Upload Status-------------------------------
            Helper.writeToFile(savedInBC + "", docNo + "_savedInBC.txt");
            if (!string.IsNullOrEmpty(documentid))
            {
                if (savedInBC)
                {
                    return Ok(new
                    {
                        status_code = 0,
                        message = "upload successfull",
                        document_id = documentid,
                    });
                }
                else
                {

                    return Ok(new
                    {
                        status_code = 1,
                        message = "Saving document link in BC failed!",
                        document_id = documentid,
                    });
                }
            }
            else
            {
                return Ok(new
                {
                    status_code = 1,
                    message = "document could not be uploaded!",
                    document_id = documentid,
                });
            }
        }
    }
}