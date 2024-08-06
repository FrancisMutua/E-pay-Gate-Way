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
    public class BMAController : ApiController
    {
        string invoiceNo = ""; string PV_x0020_No = ""; string PV_Type = "";
        string Receipt_x0020_No = ""; string Receipt_x0020_Type = "";
        string BankRecNo = ""; string CashbookNo = ""; string AIENo = "";
        string SiteUrl = Helper.siteurl;
        string library = "Budget Management and Accounting";
        //we are testing
        // GET api/<controller>
        public async Task<IHttpActionResult> GetAsync(BMA details)
        {
            string doc_type = details.Document_x0020_Type;
            string document_id = details.document_id;
            string field = "";
            string value = "";
            string base64String = "";
            if (doc_type.Trim().ToLower().Contains("invoice"))
            {
                field = "Invoice_x0020_No";
                try { value = details.Invoice_x0020_No.Trim(); } catch (Exception ex) { }
            }
            if (doc_type.Trim().ToLower().Contains("voucher"))
            {
                field = "PV_x0020_No";
                try { value = details.PV_x0020_No.Trim(); } catch (Exception ex) { }
            }
            if (doc_type.Trim().ToLower().Contains("receipt"))
            {
                field = "Receipt_x0020_No";
                try { value = details.Receipt_x0020_No.Trim(); } catch (Exception ex) { }
            }
            if (doc_type.Trim().ToLower().Contains("cashbook"))
            {
                field = "CashbookNo";
                try { value = details.CashbookNo.Trim(); } catch (Exception ex) { }
            }
            if (doc_type.Trim().ToLower().Contains("reconciliation"))
            {
                field = "BankRecNo";
                try { value = details.BankRecNo.Trim(); } catch (Exception ex) { }
            }
            if (doc_type.Trim().ToLower().Contains("aie"))
            {
                field = "AIENo";
                try { value = details.AIENo.Trim(); } catch (Exception ex) { }
            }
            Helper.writeToFile(field + "," + value, "GetBMAAsync.txt");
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
            try
            {
                using (ClientContext clientContext = new ClientContext(SiteUrl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle(library);
                    ListItem item = null;
                    if (string.IsNullOrEmpty(document_id))
                    {
                        Helper.writeToFile("document_id is blank", "FileID.txt");
                        CamlQuery query = new CamlQuery();
                        query.ViewXml = @"<View> 
                                    <Query> 
                                        <Where> 
                                            <Eq> 
                                                <FieldRef Name='" + field + "'/>" +
                                                    "<Value Type='Text'>" + value + @"</Value>" +
                                                "</Eq>" +
                                            "</Where>" +
                                        "</Query>" +
                                    "</View>";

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
                        int id = Convert.ToInt32(document_id.Replace("DOC-", "").Replace("-" + value, ""));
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
                Helper.writeToFile(ex.Message, "RetrieveDocumentErr.txt");
                return Ok(new
                {
                    status_code = 1,
                    message = ex.Message,
                    FileBase64String = base64String,
                });
            }
        }
        // POST api/<controller>
        public async Task<IHttpActionResult> PostAsync(BMA details)
        {
            try
            {
                string base64String = details.FileBase64String;
                byte[] documentBytes = Convert.FromBase64String(base64String);
                string documentid = ""; string BCNO = "";
                if (documentBytes.Length <= 0)
                {
                    return Ok(new
                    {
                        status_code = 1,
                        message = "Kindly attach a file!",
                    });
                }
                string doc_type = details.Document_x0020_Type;
                string filename = details.FileName;
                try
                {
                    invoiceNo = details.Invoice_x0020_No.Trim();
                }
                catch (Exception ex) { }
                try
                {
                    PV_x0020_No = details.PV_x0020_No;
                    PV_Type = details.PV_Type;
                }
                catch (Exception ex) { }
                try
                {
                    Receipt_x0020_No = details.Receipt_x0020_No;
                    Receipt_x0020_Type = details.Receipt_x0020_Type;
                }
                catch (Exception ex) { }
                try
                { BankRecNo = details.BankRecNo; }
                catch (Exception ex) { }
                try
                { CashbookNo = details.CashbookNo; }
                catch (Exception ex) { }
                try
                { AIENo = details.AIENo; }
                catch (Exception ex) { }

                //  Helper.writeToFile(description + "," + filename + "," + documentBytes.Length + "," + document_number, "UploadAttachmentsParams.txt");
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
                    item["Document_x0020_Type"] = doc_type;
                    if (doc_type.Equals("Invoice"))
                    {
                        if (string.IsNullOrEmpty(invoiceNo))
                        {
                            return Ok(new
                            {
                                status_code = 1,
                                message = "Invoice number is required",
                                document_id = "",
                            });
                        }
                        BCNO = invoiceNo;
                        item["Invoice_x0020_No"] = invoiceNo;
                    }
                    if (doc_type.Equals("Voucher"))
                    {
                        if (string.IsNullOrEmpty(PV_x0020_No))
                        {
                            return Ok(new
                            {
                                status_code = 1,
                                message = "Payment Voucher number is required",
                                document_id = "",
                            });
                        }
                        BCNO = PV_x0020_No;
                        if (string.IsNullOrEmpty(PV_Type))
                        {
                            return Ok(new
                            {
                                status_code = 1,
                                message = "Payment Voucher Type is required",
                                document_id = "",
                            });
                        }
                        item["PV_x0020_No"] = PV_x0020_No;
                        item["PV_Type"] = PV_Type;
                    }
                    if (doc_type.Equals("Receipt"))
                    {
                        if (string.IsNullOrEmpty(Receipt_x0020_No))
                        {
                            return Ok(new
                            {
                                status_code = 1,
                                message = "Receipt number is required",
                                document_id = "",
                            });
                        }
                        BCNO = Receipt_x0020_No;
                        if (string.IsNullOrEmpty(Receipt_x0020_Type))
                        {
                            return Ok(new
                            {
                                status_code = 1,
                                message = "Receipt Type is required",
                                document_id = "",
                            });
                        }
                        item["Receipt_x0020_No"] = Receipt_x0020_No;
                        item["Receipt_x0020_Type"] = Receipt_x0020_Type;
                    }
                    if (doc_type.Equals("Deposit Cashbook"))
                    {
                        item["CashbookNo"] = CashbookNo;
                        BCNO = CashbookNo;
                    }
                    if (doc_type.Equals("Bank Reconciliation"))
                    {
                        item["BankRecNo"] = BankRecNo;
                        BCNO = BankRecNo;
                    }
                    if (doc_type.Equals("AIE"))
                    {
                        item["AIENo"] = AIENo;
                        BCNO = AIENo;
                    }
                    item.Update();
                    client.Load(uploadFile);
                    client.Load(item, i => i["ID"]);
                    client.ExecuteQuery();
                    documentid = "BMA_" + item["ID"];
                    Helper.writeToFile("Uplaoded", "UploadAttachments.txt");
                    string parameters = "document_id=" + Helper.EncryptNew(documentid);
                    string url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?" + parameters;

                    // string url = "https://jumuikapay.court.go.ke:92/EDMS/documentViewer.aspx?document_id=" + documentid + "&document_no=" + BCNO + "&module=BMA";
                    Helper.writeToFile("url=" + url, "url.txt");
                    //------------------------------Save View Link-------------------------------
                    if (!string.IsNullOrEmpty(documentid))
                        try { Helper.saveAttachment(BCNO, url, documentid, "BMA", filename,""); } catch (Exception ex) { Helper.writeToFile(ex.Message, "BMA_saveAttachment.txt"); }
                }
                return Ok(new
                {
                    status_code = 0,
                    message = "upload successfull",
                    document_id = documentid,
                });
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
