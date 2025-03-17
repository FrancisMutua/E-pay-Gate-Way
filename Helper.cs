using Microsoft.SharePoint.Client;
using System;
using System.Collections.Generic;
using System.Configuration;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Web;

namespace SharepointApp
{
    public class Helper
    {
        public static string siteurl = ConfigurationManager.AppSettings["siteurl"] + "";
        public static string ODATA_URI = ConfigurationManager.AppSettings["ODATA_URI"] + "";
        public static string baseurl = ConfigurationManager.AppSettings["BASE_URI"] + "";
        public static string Doc_ViewUrl = ConfigurationManager.AppSettings["Doc_ViewUrl"] + "";
        public static string CTS_Docs_Base_Url = ConfigurationManager.AppSettings["CTS_Docs_Base_Url"] + "";
        public static string Doc_Upload_API = ConfigurationManager.AppSettings["Doc_Upload_API"] + "";
        public static string key = "OsakanaW0SY3MamuVuusyAVa+ndUKane";
        private static readonly string iv = "W1MunduVath31Mun";
        public class FileDetails
        {
            public byte[] FileBytes { get; set; }
            public string document_number { get; set; }
            public string file_extension { get; set; }
            public string docment_type { get; set; }
            public string description { get; set; }
            public string filename { get; set; }
        }
        public class QueryFileParams
        {
            public string document_number { get; set; }
            public string docment_type { get; set; }
        }
        public class BMA
        {
            public string FileBase64String { get; set; }
            public string Document_x0020_Type { get; set; }
            public string FileName { get; set; }
            //Invoice
            public string Invoice_x0020_No { get; set; }

            //Payment Voucher
            public string PV_x0020_No { get; set; }
            public string PV_Type { get; set; }

            //Receipt
            public string Receipt_x0020_No { get; set; }
            public string Receipt_x0020_Type { get; set; }
            //Deposit Cashbook
            public string BankRecNo { get; set; }
            //Deposit Cashbook
            public string CashbookNo { get; set; }
            //AIE
            public string AIENo { get; set; }
            public string document_id { get; set; }
        }
        public class HRM
        {
            public string FileBase64String { get; set; }
            public string FileName { get; set; }
            public string BCNO { get; set; }
            public string Document_x0020_Type { get; set; }
            public string Employee_x0020_No { get; set; }
            public string Employee_x0020_First_x0020_Name { get; set; }
            public string Employee_x0020_Middle_x0020_Name { get; set; }
            public string Employee_x0020_Last_x0020_Name { get; set; }
            public string document_id { get; set; }
        }
        public class MetaData
        {
            public byte[] FileContent { get; set; }
            public string FileBase64String { get; set; }
            public string FileName { get; set; }
            public string Module { get; set; }
            public string DocumentNo { get; set; }
            public string DocumentType { get; set; }
            public string Description { get; set; }
            public string TableId { get; set; }
            public string StaffNo { get; set; }
            public string Employee_First_Name { get; set; }
            public string Employee_Middle_Name { get; set; }
            public string Employee_Last_Name { get; set; }
            public string document_id { get; set; }
            public string VendorNo { get; set; }
            public string Subject { get; set; }
            public string Ref_No { get; set; }
            public string Ref_Id { get; set; }
            public string LineNo { get; set; }
        }
        public static string getLibraryname(string module)
        {
            string library = "";
            if (module.Equals("BMA"))
                library = "Budget Management and Accounting";
            if (module.Equals("HRMD"))
                library = "Human Resource Management and Development";
            if (module.Equals("SCM"))
                library = "Supply Chain Management";
            if (module.Equals("PJM"))
                library = "Project Management";
            if (module.Equals("AGRC"))
                library = "Audit Governance Risk and Compliance";
            if (module.Equals("CRM"))
                library = "Customer Relations Management";
            if (module.Equals("EPM"))
                library = "E-Procurement";
            if (module.Equals("ERM"))
                library = "E-Recruitment";
            if (module.Equals("FNC"))
                library = "Finance";
            if (module.Equals("PAYMENT_FILE"))
                library = "Payment Files";
            if (module.Equals("MEMO"))
                library = "Internal Memo";
            if (module.Equals("LBS"))
                library = "CTS Library Service";
            return library;
        }
        public static void updateDocumentId(string library, string documentId, string module, string siteurl = "")
        {
            try
            {
                writeToFile(library + "," + documentId + "," + module, module + "_updateDocumentId1.txt");
                int item_id = Convert.ToInt32((documentId.Replace(module + "_", "") + "").Trim());
                writeToFile(item_id + "", module + "_updateDocumentId2.txt");
                using (ClientContext clientContext = new ClientContext(siteurl))
                {
                    // Assume that the web site has a library named "Other Documents".
                    List formLib = clientContext.Web.Lists.GetByTitle(library);
                    ListItem item = formLib.GetItemById(item_id);
                    clientContext.Load(item);
                    FieldCollection fields = formLib.Fields;
                    clientContext.Load(fields);
                    clientContext.ExecuteQuery();
                    item["DocumentId"] = documentId;
                    item.Update();
                    clientContext.ExecuteQuery();
                }
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, "updateDocumentIdErr.txt");
            }
        }
        public static string EncryptNew(string plainText)
        {
            using (Aes aes = Aes.Create())
            {
                aes.Key = Encoding.UTF8.GetBytes(key);
                aes.IV = Encoding.UTF8.GetBytes(iv);

                ICryptoTransform encryptor = aes.CreateEncryptor(aes.Key, aes.IV);

                using (MemoryStream ms = new MemoryStream())
                {
                    using (CryptoStream cs = new CryptoStream(ms, encryptor, CryptoStreamMode.Write))
                    {
                        using (StreamWriter sw = new StreamWriter(cs))
                        {
                            sw.Write(plainText);
                        }
                    }
                    return Convert.ToBase64String(ms.ToArray());
                }
            }
        }

        public static string DecryptNew(string cipherText)
        {
            byte[] cipherTextBytes = Convert.FromBase64String(cipherText);
            byte[] keyBytes = Encoding.UTF8.GetBytes(key);
            byte[] ivBytes = Encoding.UTF8.GetBytes(iv);

            if (keyBytes.Length != 32 || ivBytes.Length != 16)
            {
                throw new ArgumentException("Key must be 32 bytes and IV must be 16 bytes.");
            }

            using (Aes aes = Aes.Create())
            {
                aes.Key = keyBytes;
                aes.IV = ivBytes;
                aes.Padding = PaddingMode.PKCS7;

                ICryptoTransform decryptor = aes.CreateDecryptor(aes.Key, aes.IV);

                using (MemoryStream msDecrypt = new MemoryStream(cipherTextBytes))
                {
                    using (CryptoStream csDecrypt = new CryptoStream(msDecrypt, decryptor, CryptoStreamMode.Read))
                    {
                        using (StreamReader srDecrypt = new StreamReader(csDecrypt))
                        {
                            return srDecrypt.ReadToEnd();
                        }
                    }
                }
            }
        }
        public static bool saveAttachment(string docno, string link, string document_id, string module, string FileName, string tableid, string lineNo = "", string descr = "")
        {
            bool savedInBC = false;
            try
            {

                Helper.writeToFile(docno + "," + link + "," + document_id + "," + module + "," + FileName + ",lineNo=" + lineNo, docno.Replace("/", "_").Replace("-", "_").Replace(" ", "_") + "_saveAttachment.txt");
                /*Attachments.Attachments card = new Attachments.Attachments();
                Attachments.Attachments_Service svc = new Attachments.Attachments_Service();
                svc.Url = baseurl + "Page/Attachments";
                svc.UseDefaultCredentials = true;
                card.Document_No = docno;
                card.DocumentID = document_id;
                card.Link = link;
                card.Module = module;
                card.FileName = FileName;
                svc.Create(ref card);*/
                OutwardPayments.OutwardPayment svc = new OutwardPayments.OutwardPayment();
                svc.Url = baseurl + "Codeunit/OutwardPayment";
                svc.UseDefaultCredentials = true;
                string mess = "";
                if (string.IsNullOrEmpty(lineNo))
                {
                    Helper.writeToFile(svc.Url, docno.Replace("/", "_").Replace("-", "_").Replace(" ", "_") + "InsertDocDBMSExec.txt");
                    mess = svc.InsertDocDBMS(docno, link, module, FileName, document_id, tableid, descr);
                }
                else
                {
                    Helper.writeToFile(svc.Url, docno.Replace("/", "_").Replace("-", "_").Replace(" ", "_") + "ModifyDocDBMSExec.txt");
                    mess = svc.ModifyDocDBMS(Convert.ToInt32(lineNo), link, FileName, module, descr);
                }
                Helper.writeToFile(mess, docno.Replace("/", "_").Replace("-", "_").Replace(" ", "_") + "_InsertDocDBMS.txt");
                savedInBC = true;
            }
            catch (Exception ex)
            {
                Helper.writeToFile(ex.Message, docno.Replace("/", "_").Replace("-", "_").Replace(" ", "_") + "_saveAttachmentErr.txt");
            }
            return savedInBC;
        }

        public static string Encrypt(string toEncrypt, bool useHashing)
        {
            byte[] keyArray;
            byte[] toEncryptArray = UTF8Encoding.UTF8.GetBytes(toEncrypt);

            System.Configuration.AppSettingsReader settingsReader =
                                                new AppSettingsReader();
            // Get the key from config file

            //(string)settingsReader.GetValue("Encryption_Key", typeof(String));
            //System.Windows.Forms.MessageBox.Show(key);
            //If hashing use get hashcode regards to your key
            if (useHashing)
            {
                MD5CryptoServiceProvider hashmd5 = new MD5CryptoServiceProvider();
                keyArray = hashmd5.ComputeHash(UTF8Encoding.UTF8.GetBytes(key));
                //Always release the resources and flush data
                // of the Cryptographic service provide. Best Practice

                hashmd5.Clear();
            }
            else
                keyArray = Convert.FromBase64String(key);

            TripleDESCryptoServiceProvider tdes = new TripleDESCryptoServiceProvider();
            //set the secret key for the tripleDES algorithm
            tdes.Key = keyArray;
            //mode of operation. there are other 4 modes.
            //We choose ECB(Electronic code Book)
            tdes.Mode = CipherMode.ECB;
            //padding mode(if any extra byte added)

            tdes.Padding = PaddingMode.PKCS7;

            ICryptoTransform cTransform = tdes.CreateEncryptor();
            //transform the specified region of bytes array to resultArray
            byte[] resultArray =
              cTransform.TransformFinalBlock(toEncryptArray, 0,
              toEncryptArray.Length);
            //Release resources held by TripleDes Encryptor
            tdes.Clear();
            //Return the encrypted data into unreadable string format
            return Convert.ToBase64String(resultArray, 0, resultArray.Length);
        }
        public static string Decrypt(string cipherString, bool useHashing)
        {
            byte[] keyArray;
            //get the byte code of the string

            byte[] toEncryptArray = Convert.FromBase64String(cipherString);

            System.Configuration.AppSettingsReader settingsReader =
                                                new AppSettingsReader();
            //Get your key from config file to open the lock!
            //(string)settingsReader.GetValue("Encryption_Key", typeof(String));

            if (useHashing)
            {
                //if hashing was used get the hash code with regards to your key
                MD5CryptoServiceProvider hashmd5 = new MD5CryptoServiceProvider();
                keyArray = hashmd5.ComputeHash(UTF8Encoding.UTF8.GetBytes(key));
                //release any resource held by the MD5CryptoServiceProvider

                hashmd5.Clear();
            }
            else
            {
                //if hashing was not implemented get the byte code of the key
                keyArray = Convert.FromBase64String(key);
            }

            TripleDESCryptoServiceProvider tdes = new TripleDESCryptoServiceProvider();
            //set the secret key for the tripleDES algorithm
            tdes.Key = keyArray;
            //mode of operation. there are other 4 modes. 
            //We choose ECB(Electronic code Book)

            tdes.Mode = CipherMode.ECB;
            //padding mode(if any extra byte added)
            tdes.Padding = PaddingMode.PKCS7;

            ICryptoTransform cTransform = tdes.CreateDecryptor();
            byte[] resultArray = cTransform.TransformFinalBlock(
                                 toEncryptArray, 0, toEncryptArray.Length);
            //Release resources held by TripleDes Encryptor                
            tdes.Clear();
            //return the Clear decrypted TEXT
            return UTF8Encoding.UTF8.GetString(resultArray);
        }
        public static string getFiletypes(string filename)
        {
            // Get the file extension
            string fileExtension = System.IO.Path.GetExtension(filename).ToLower();

            // Determine the file type
            string fileType;
            switch (fileExtension)
            {
                case ".pdf":
                    fileType = "application/pdf";
                    break;
                case ".jpg":
                case ".jpeg":
                    fileType = "image/jpeg";
                    break;
                case ".png":
                    fileType = "image/png";
                    break;
                case ".gif":
                    fileType = "image/gif";
                    break;
                case ".bmp":
                    fileType = "image/bmp";
                    break;
                case ".tiff":
                case ".tif":
                    fileType = "image/tiff";
                    break;
                case ".svg":
                    fileType = "image/svg+xml";
                    break;
                case ".xls":
                    fileType = "application/vnd.ms-excel";
                    break;
                case ".xlsx":
                    fileType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
                    break;
                case ".doc":
                    fileType = "application/msword";
                    break;
                case ".docx":
                    fileType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
                    break;
                case ".ppt":
                    fileType = "application/vnd.ms-powerpoint";
                    break;
                case ".pptx":
                    fileType = "application/vnd.openxmlformats-officedocument.presentationml.presentation";
                    break;
                case ".txt":
                    fileType = "text/plain";
                    break;
                case ".csv":
                    fileType = "text/csv";
                    break;
                case ".html":
                case ".htm":
                    fileType = "text/html";
                    break;
                case ".xml":
                    fileType = "application/xml";
                    break;
                case ".json":
                    fileType = "application/json";
                    break;
                case ".zip":
                    fileType = "application/zip";
                    break;
                case ".rar":
                    fileType = "application/x-rar-compressed";
                    break;
                case ".7z":
                    fileType = "application/x-7z-compressed";
                    break;
                case ".mp3":
                    fileType = "audio/mpeg";
                    break;
                case ".wav":
                    fileType = "audio/wav";
                    break;
                case ".mp4":
                    fileType = "video/mp4";
                    break;
                case ".avi":
                    fileType = "video/x-msvideo";
                    break;
                case ".mov":
                    fileType = "video/quicktime";
                    break;
                case ".wmv":
                    fileType = "video/x-ms-wmv";
                    break;
                default:
                    fileType = "application/octet-stream"; // Default binary type
                    break;
            }
            return fileType;
        }
        /*public static void writeToFile(String content, String filename = "data.txt")
        {
            string FileLocation = "C:\\SPLogs\\" + filename;
            string text = "";
            try
            {
                StreamWriter w = new StreamWriter(FileLocation);
                string v = (content + " Time is " + DateTime.Now);
                w.Write(v);
                w.Close();
            }
            catch (Exception ex) { }
        }*/
        public static void writeToFile(String content, String filename)
        {
            try
            {
                DateTime currentDate = DateTime.Now.Date;
                // Create a log file name based on the current date
                string SubFolder = $"Log_{currentDate:yyyy-MM-dd}";
                string folderPath = "E:\\SPLogs\\" + SubFolder; // Specify the subfolder name
                string filePath = Path.Combine(folderPath, filename);

                // Check if the directory exists, and create it if it doesn't
                if (!Directory.Exists(folderPath))
                {
                    Directory.CreateDirectory(folderPath);
                }

                using (StreamWriter w = new StreamWriter(filePath))
                {
                    string v = content + " Time is " + DateTime.Now;
                    w.Write(v);
                }
            }
            catch (Exception ex)
            {
                // Handle the exception as needed
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

        }
    }
}