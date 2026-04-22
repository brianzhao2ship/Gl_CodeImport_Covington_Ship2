using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using System.Net.Mail;
using System.Windows.Forms;
using Renci.SshNet;
using Renci.SshNet.Sftp;
using System.Web.UI.WebControls.Expressions;
using System.Text;
using Renci.SshNet.Common;
using System.Configuration;
using System.Diagnostics;
//using EDIuploadFile.TwoShipAPI;
using System.Net;
using System.Data;
using System.Reflection;
using System.Data.SqlTypes;
using Microsoft.VisualBasic.FileIO;
using EDIuploadFile;
using System.Data.OleDb;
using EDIuploadFile.ServiceReference1;

namespace EmployeeImport
{
    class Program
    {
        public static string emailSubject = "Import GL Codes Ship2 Client# " + ConfigurationManager.AppSettings["ClientId"] + " Client Name: " + ConfigurationManager.AppSettings["ClientName"];
        private static readonly string ftpPathFolder = ConfigurationManager.AppSettings["ftpPathFolder"];
        private static readonly string localBackupFolder = ConfigurationManager.AppSettings["localBackupFolder"];
        private static readonly string localLogsFolder = ConfigurationManager.AppSettings["localLogsFolder"];
        private static readonly string host = ConfigurationManager.AppSettings["host"];
        private static readonly string ftpUsername = ConfigurationManager.AppSettings["ftpUsername"];
        private static readonly string ftpPassword = ConfigurationManager.AppSettings["ftpPassword"];
        private static readonly string ftpPortNumber = ConfigurationManager.AppSettings["ftpPortNumber"];
        private static readonly string ClientId = ConfigurationManager.AppSettings["ClientId"];
        //private static readonly string UserId = ConfigurationManager.AppSettings["UserId"];
        private static readonly string WS_Key = ConfigurationManager.AppSettings["WS_Key"];
        private static readonly string WSKeyLevel = ConfigurationManager.AppSettings["WSKeyLevel"];
        public static string exePath = System.IO.Path.GetDirectoryName(System.Reflection.Assembly.GetEntryAssembly().Location);
        private static readonly string instance_url = ConfigurationManager.AppSettings["instance_url"];
        public static string endpoint_address = "https://beta.2ship.com/SOAP.svc/ws";
        // private readonly ShipM8.Repository.ShipM8Entities db_ShipM8 = new ShipM8.Repository.ShipM8Entities();
        // "/Upload/";//path should end with /

        public static bool deleteFileFromSftp = false;
        public static string logpath = "";
        public static int counttransactions = 0;
        public static int counttransactionsExecute = 0;
        public static StringBuilder errorlist = new StringBuilder();
        public static int errors = 0;
        public static string savedpath = "";
        public static string savedfile = "";
        public static int counterrors = 0;
        public static int linenum = 0;
        public static readonly List<Tuple<bool, string>> errorOnFiles = new List<Tuple<bool, string>>();
        //Ship2
        public static string connectionString = @"Data Source=ship2-db-prod1.czghv3qvzegt.ca-central-1.rds.amazonaws.com;Initial Catalog=ShipM8;User ID=2ShipWeb;Password=nx6125lg8";
        //Beta Ship   2ShipWebDev          NerveDev05
        public static string connectionStringBETA = @"Data Source=52.60.45.33,1433\BETA;Initial Catalog=ShipM8;User ID=2ShipWebDev;Password=NerveDev05";
        public static StreamWriter log = new StreamWriter(exePath + "\\Logs\\Logs.txt");

        static void Main(string[] args)
        {
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);

            DownloadFilesFromSftp();
            log.Close();
        }
       //1
        public static void DownloadFilesFromSftp()
        {
            logpath = localLogsFolder + "Log" + "_" + DateTime.Now.ToString("MMddyyyy hh mm tt") + ".txt";
            File.AppendAllText(logpath, "*********************************************************************" + "\r\n");
            File.AppendAllText(logpath, "\r\n" + DateTime.Now.ToString("MM/dd/yyyy hh:mm tt") + "\r\n");
            string filenamedelete = "";
            using (var sftp = new SftpClient(host, Convert.ToInt32(ftpPortNumber), ftpUsername, ftpPassword))
            {
                //****STEP 1*****Connect to SFTP
                try
                {
                    sftp.Connect();
                    File.AppendAllText(logpath, "Connected to sfpt -" + DateTime.Now.ToString("MM/dd/yyyy hh:mm tt") + "\r\n");
                }
                catch (Exception ex)
                {
                    counterrors++;
                    File.AppendAllText(logpath, "Connected to :" + "test!!! " + "\r\n" + ex + "\r\n" + counterrors + "\r\n" + " LIne :" + linenum + "\r\n");
                }
                //****STEP 2****Get first file in the Directory 
                var files = sftp.ListDirectory(ftpPathFolder);
                File.AppendAllText(logpath, "Get first file in the Directory   " + "\r\n");
                if (files.Count() == 0)
                {
                    File.AppendAllText(logpath, "File not found! " + "\r\n");
                    SendMailMessage("File not found! ", "ERROR! - " + emailSubject);
                }
                else
                {
                    foreach (var file in files)
                    {
                        filenamedelete = file.Name;
                        savedfile = file.Name + "_" + DateTime.Now.ToString("MMddyyyy hhmm tt") + ".csv";
                        File.AppendAllText(logpath, "Moved data from sftp to file name: " + savedfile + "\r\n");
                        try
                        {
                            using (var file1 = File.OpenWrite(localBackupFolder + savedfile))
                            {
                                sftp.DownloadFile(ftpPathFolder + file.Name, file1);
                            }

                            //  DataTable imported_data = GetDataTabletFromTXT_File(localBackupFolder + savedfile);
                            // DataTable imported_data = GetDataTabletFromCSVFile(localBackupFolder + savedfile);

                            //DeleteGLDepartments();


                            //GL Codes
                            AddGLDepartmentsFromCsvFile(file.Name);
                            //Matter Numbers
                            //AddDepartmentsFromCsvFile(file.Name);


                            //dddddddddddd sdfdsds qwqw qweqw qewwww
                            //  AddGLDepartmentsFromDataTable(imported_data);

                            //if (imported_data == null)
                            //{
                            //    deleteFileFromSftp = false;
                            //    SendMailMessage("Can't imported_data == null" + savedfile, "ERROR! - " + emailSubject);
                            //    return;

                            //}
                            //else
                            //{
                            //    bool insert = true;
                            //    insert = SaveImportDataToDatabase3(imported_data);
                            //    if (!insert)
                            //        SendMailMessage("Import Employee failed!", "ERROR! - " + emailSubject);
                            //    else
                            //        deleteFileFromSftp = true;
                            //}                            
                        }
                        catch (Exception ex)
                        {                            
                            SendMailMessage("Import failed " + linenum + ex, "ERROR! - " + emailSubject);
                            File.AppendAllText(logpath, "Can't delete file from SFTP - " + ex.ToString() + DateTime.Now.ToString("MM/dd/yyyy hh:mm tt") + "\r\n");
                        }
                    }
                }//else
               
                string sftpp = ftpPathFolder;

                //Delete from SFTP
                if (errorOnFiles.Any(err => err.Item1 == true))
                {
                    string errorMessage = "Imported failed, error on Files:\n";

                    errorOnFiles.Where(err => err.Item1 == true).Select(err => err.Item2).Distinct().ToList().ForEach(fl => errorMessage += fl + "\n");
                    SendMailMessage(errorMessage, "ERROR! - " + emailSubject);
                }
                else
                {
                    if (errorOnFiles.Any(err => err.Item1 == false))
                    {
                        foreach (string itemFileToDelete in errorOnFiles.Where(err => err.Item1 == false).Select(err => err.Item2).Distinct().ToList())
                        {
                            try
                            {
                                sftp.DeleteFile(ftpPathFolder + itemFileToDelete);
                            }
                            catch (Exception ex)
                            {
                                SendMailMessage("Delete file failed " + ex + " filename: " + itemFileToDelete, "ERROR! - " + emailSubject);
                            }
                        }
                    }
                }

                //if (deleteFileFromSftp)
                //{
                //    try { 
                //        sftp.DeleteFile(ftpPathFolder+ filenamedelete); }
                //    catch (Exception ex)
                //    {
                //        SendMailMessage("Delete file failed "+ ex, "ERROR! - " + emailSubject);
                //    }

                //}

                sftp.Disconnect();
                File.AppendAllText(logpath, " sftp.Disconnect() - " + DateTime.Now.ToString("MM/dd/yyyy hh:mm tt") + "\n");
            }//using

        }// DownloadFilesFromSftp()

        //2
        private static DataTable GetDataTabletFromTXT_File(string csv_file_path)
        {
            int rows = 0;
            DataTable csvData = new DataTable();
            try
            {
                using (TextFieldParser csvReader = new TextFieldParser(csv_file_path))
                {
                    csvReader.SetDelimiters(new string[] { " " });
                    csvReader.HasFieldsEnclosedInQuotes = true;
                    string[] colFields = csvReader.ReadFields();
                    foreach (string column in colFields)
                    {
                        DataColumn datecolumn = new DataColumn(column);
                        datecolumn.AllowDBNull = true;
                        csvData.Columns.Add(datecolumn);
                    }
                    while (!csvReader.EndOfData)
                    {
                        string[] fieldData = csvReader.ReadFields();
                        //Making empty value as null
                        for (int i = 0; i < fieldData.Length; i++)
                        {
                            if (fieldData[i] == "")
                            {
                                fieldData[i] = null;
                            }
                        }
                        csvData.Rows.Add(fieldData);
                    }
                }
            }
            catch (Exception ex)
            {
                SendMailMessage("The file contains wrong data      " + ex.ToString(), "Exception! - " + emailSubject);
                return null;
            }
            return csvData;
        }
        private static DataTable GetDataTabletFromCSVFile(string csv_file_path)
        {
            int rows = 0;
            DataTable csvData = new DataTable();
            try
            {
                using (TextFieldParser csvReader = new TextFieldParser(csv_file_path))
                {
                    csvReader.SetDelimiters(new string[] { "," });
                    csvReader.HasFieldsEnclosedInQuotes = true;
                    string[] colFields = csvReader.ReadFields();
                    foreach (string column in colFields)
                    {
                        DataColumn datecolumn = new DataColumn(column);
                        datecolumn.AllowDBNull = true;
                        csvData.Columns.Add(datecolumn);
                    }
                    while (!csvReader.EndOfData)
                    {
                        string[] fieldData = csvReader.ReadFields();
                        //Making empty value as null
                        for (int i = 0; i < fieldData.Length; i++)
                        {
                            if (fieldData[i] == "")
                            {
                                fieldData[i] = null;
                            }
                        }
                        csvData.Rows.Add(fieldData);
                    }
                }
            }
            catch (Exception ex)
            {
                SendMailMessage("The file contains wrong data      " + ex.ToString(), "Exception! - " + emailSubject);
                return null;
            }
            return csvData;
        }

        //3
        private static bool SaveImportDataToDatabase3(DataTable imported_data)
        {
            //1. Validate file check all restrictions + add to new list of objects
            //2.Write errors in new list 
            //3. For all items in good list delete/insert one try



            //-----------------------------------------------
            string responseString = "<br />" + "List of invalid records :" + "<br />";
            List<GLCode> goodListGL = new List<GLCode>();
            List<Employee> goodListEmployee = new List<Employee>();
            int countInsert = 0;
            int totalrows = 0;
            int notValidToInsert = 0;
            foreach (DataRow importRow in imported_data.Rows)
            {
                //first check the file if all records are valid to insert into db
                try
                {
                    Employee employee = new Employee();
                    GLCode gLCode = new GLCode();
                    totalrows++;

                    //verify all mandatory fields 
                    string columnName = "";
                    columnName = "Cost Center";
                    if (string.IsNullOrEmpty(importRow[columnName].ToString()) || importRow[columnName].ToString().Length > 250)
                    {
                        responseString += " " + "   Line: " + totalrows +  importRow[columnName].ToString() + " Cannot be Null - " + columnName + " <br />";
                        notValidToInsert++;
                        continue;
                    }
                    string verStoreName="";
                    gLCode.StoreName = string.IsNullOrEmpty(importRow[columnName].ToString()) ? "" : (importRow[columnName].ToString());
                    verStoreName= string.IsNullOrEmpty(importRow[columnName].ToString()) ? "" : (importRow[columnName].ToString());
                    
                    string str = importRow[columnName].ToString();
                    columnName = "BLC";
                    if (string.IsNullOrEmpty(importRow[columnName].ToString()) || importRow[columnName].ToString().Length > 250)
                    {
                        responseString += " " + "   Line: " + totalrows + importRow[columnName].ToString() + " Cannot be Null - " + columnName + " <br />";
                        notValidToInsert++;
                        continue;
                    }
                    string _4digits = importRow[columnName].ToString();
                    
                    while (_4digits.Length < 4)
                    {
                        _4digits = string.Concat("0", _4digits);
                    }
                    
                    gLCode.DepartmentID = _4digits;//string.IsNullOrEmpty(importRow[columnName].ToString()) ? "" : (importRow[columnName].ToString());
                    gLCode.GLcode = _4digits;// string.IsNullOrEmpty(importRow[columnName].ToString()) ? "" : (importRow[columnName].ToString());
                   
                    //new
                   // gLCode.AppovalGroupID
                   string AppovalGroupName= string.IsNullOrEmpty(importRow["Business"].ToString()) ? "" : (importRow["Business"].ToString());
                    int appGrId = 0;
                    

                    //---------------
                    
                    gLCode.AppovalGroupID = appGrId;
                    gLCode.ClientID = Convert.ToInt32(ClientId);// default
                    gLCode.UserID = 0;

                    var  uniq= goodListGL.Where(c =>(c.DepartmentID ==_4digits) && (c.StoreName== verStoreName)).ToList();

                    if (uniq.Count > 0)//avoid duplicates 
                    {
                        responseString += " " + "   Line: " + totalrows + " in columns BLC : " + _4digits + "  Cost Center : " + verStoreName + " Duplicates " + " <br />";
                        notValidToInsert++;
                    }
                    else
                    {
                        goodListGL.Add(gLCode);
                        countInsert++;
                    }
                    _4digits = "";                  
                }
                catch (Exception ex)
                {
                    deleteFileFromSftp = false;
                    SendMailMessage("Import failed " + "   " + ex.ToString(), "Exception! - " + emailSubject);
                }
            }
            if (goodListGL.Count>0)
            {
                DeleteGLDepartments();

                AddGLDepartments(goodListGL);
            }
            
           SendMailMessage("Client ID=" + ClientId + "<br />" + "  Valid to insert GlCode - " + countInsert + "<br />" + " Total rows in the file - " + totalrows + "<br />" + " Not Valid to insert : "+ notValidToInsert + "<br />" + responseString, emailSubject);           

            return true;
        }

        static bool DeleteGLDepartments()
        {
            log.WriteLine("Connecting to TwoShipWS.I2ShipServiceClient... ");
            log.WriteLine("");
            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls12;
                I2ShipServiceClient server = new I2ShipServiceClient("Secured2ShipWSBinding_I2ShipService", instance_url);
                server.Endpoint.Binding.SendTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.OpenTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.CloseTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.ReceiveTimeout = new TimeSpan(0, 20, 0);

                var deleteGLRequest = new DeleteGLDepartmentsRequest { WS_Key = WS_Key, WSKeyLevel = WSKeyLevelType.Client };
                var deleteGl = server.DeleteGLDepartments(deleteGLRequest);
                string gl_ListEmail = "";
                List<string> lsOrdersLog = new List<string>();
            }
            catch (Exception ex)
            {
                log.WriteLine(ex.ToString());
                return false;
            }
            log.WriteLine("End of DeleteGLDepartments transaction");
            log.WriteLine("");
            return true;
        }
        static bool AddGLDepartments(List<GLCode> newGLcode)
        {
            log.WriteLine("Connecting to TwoShipWS.I2ShipServiceClient... ");
            log.WriteLine("");

            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls12;
                I2ShipServiceClient server = new I2ShipServiceClient("Secured2ShipWSBinding_I2ShipService", instance_url);
                server.Endpoint.Binding.SendTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.OpenTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.CloseTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.ReceiveTimeout = new TimeSpan(0, 20, 0);

                List<GLDepartmentToAdd> departementrs = new List<GLDepartmentToAdd>();
                for (int i = 0; i < newGLcode.Count; i++)
                {
                    departementrs.Add(new GLDepartmentToAdd()
                    {
                        DepartmentName = newGLcode[i].DepartmentID,
                        
                        GLDepartmentStoresList = new GLDepartmentStore[]
                             {
                                  new GLDepartmentStore()
                                  {                                      
                                      GLCode=newGLcode[i].GLcode,
                                      StoreName=newGLcode[i].StoreName,
                                   
                                      ApprovalGroupID=newGLcode[i].AppovalGroupID
                                      
                                  }
                             }
                    });
                }
                var test = departementrs.ToArray();
                var _addGLDepartments = new AddGLDepartmentsRequest()
                {
                    WSKeyLevel = WSKeyLevelType.Client,
                    WS_Key = WS_Key,
                    GLDepartmentsList = departementrs.ToArray()                                
                };
                try
                {
                    var addGl = server.AddGLDepartments(_addGLDepartments);
                    var t1 = addGl.ErrorMessage;
                    var t2 = addGl.ExtensionData;
                    var t3 = addGl.Success;
                    if(addGl.Success)
                        SendMailMessage("Succcess Insert GL Codes!!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage + "<br />" + addGl.ExtensionData, emailSubject);            
                }
                catch(Exception ex)
                {
                    SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + "<br />"+ ex.Message , emailSubject);
                }
                string gl_ListEmail = "";
                List<string> lsOrdersLog = new List<string>();
            }
            catch (Exception ex)
            {
                log.WriteLine(ex.ToString());
                return false;
            }
            log.WriteLine("End of AddGLDepartments transaction");
            log.WriteLine("");
           
            return true;
        }

        #region Direct Add GL Departments 

        static bool AddGLDepartmentsFromCsvFile(string fileName)
        {
            log.WriteLine("Connecting to TwoShipWS.I2ShipServiceClient... ");
            log.WriteLine("");

            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls12;
                I2ShipServiceClient server = new I2ShipServiceClient("Secured2ShipWSBinding_I2ShipService", instance_url);
                server.Endpoint.Binding.SendTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.OpenTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.CloseTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.ReceiveTimeout = new TimeSpan(0, 20, 0);

                List<GLDepartmentToAdd> glDepartmentsToAddIntoDb = new List<GLDepartmentToAdd>();

                #region Old Version

                //// Read a text file line by line.  
                //string[] lines = File.ReadAllLines(localBackupFolder + savedfile);

                //foreach (string line in lines)
                //{
                //    if (line != "")
                //    {
                //        string[] splitedStr = line.Split(' ');
                //        //1101 102 10000-10036 902
                //        string sub0 = splitedStr[0];//1101--1101 100 10000-10006 903"
                //        string sub1 = splitedStr[1];//100
                //        string sub2 = splitedStr[2];//1000-10006
                //        string sub3 = splitedStr[3];//903
                //        departementrs.Add(new GLDepartmentToAdd()
                //        {

                //            DepartmentName = splitedStr[0],
                //            //1101 102 10000-10036 902
                //            GLDepartmentStoresList = new GLDepartmentStore[]
                //                 {
                //                  new GLDepartmentStore()
                //                  {
                //                      StoreName=splitedStr[1],// !="" ? "":splitedStr[0],
                //                      GLCode=" ",//line,
                //                      Store3=splitedStr[2] ,//!="" ? "" : splitedStr[1],
                //                      Store4=splitedStr[3] ,//!="" ? "" : splitedStr[2],
                //                                            //    Store5=splitedStr[1] ,//!="" ? "" : splitedStr[3]
                //                  }
                //                 }
                //        });
                //    }

                //}

                #endregion

                #region Get Data from Files

                string[] lines = File.ReadAllLines(localBackupFolder + savedfile);

                using (TextFieldParser parser = new TextFieldParser(new StringReader(string.Join(Environment.NewLine, lines))))
                {
                    parser.TextFieldType = FieldType.Delimited;
                    parser.SetDelimiters(","); // Change to " " if space-delimited
                    parser.HasFieldsEnclosedInQuotes = true;

                    try
                    {
                        bool isHeader = true;

                        while (!parser.EndOfData)
                        {
                            string[] fields = parser.ReadFields();
                            if (fields == null || fields.Length == 0)
                                continue;

                            if (isHeader)
                            {
                                isHeader = false;
                                continue;
                            }

                            //Old implementation Activity-IsActive
                            //string departmentName = (fields.ElementAtOrDefault(3) ?? string.Empty).Trim() + (string.IsNullOrWhiteSpace(fields.ElementAtOrDefault(4)) ? string.Empty : "-" + (fields.ElementAtOrDefault(4) ?? string.Empty).Trim());

                            string departmentName = (fields.ElementAtOrDefault(0) ?? string.Empty).Trim() + "-" + (fields.ElementAtOrDefault(3) ?? string.Empty).Trim() + (string.IsNullOrWhiteSpace(fields.ElementAtOrDefault(4)) ? string.Empty : "-" + (fields.ElementAtOrDefault(4) ?? string.Empty).Trim());

                            //if (string.IsNullOrEmpty(departmentName) || glDepartmentsToAddIntoDb.Any(dpt => dpt.DepartmentName == departmentName))
                            //{
                            //    continue;
                            //}

                            if (!glDepartmentsToAddIntoDb.Any(dpt => dpt.DepartmentName == departmentName))
                            {
                                glDepartmentsToAddIntoDb.Add(new GLDepartmentToAdd()
                                {
                                    DepartmentName = departmentName,

                                    //1101 102 10000-10036 902
                                    GLDepartmentStoresList = new GLDepartmentStore[]
                                                 {
                                                    new GLDepartmentStore()
                                                    {
                                                        GLCode = (fields.ElementAtOrDefault(0) ?? string.Empty).Trim(),//line,
                                                        StoreName = (fields.ElementAtOrDefault(1) ?? string.Empty).Trim() + "," + (fields.ElementAtOrDefault(2) ?? string.Empty).Trim() , // Washington, DC// !="" ? "":splitedStr[0],
                                                        Store3 = "Office Supplies"
                                                    }
                                                 }
                                });
                            }
                            else 
                            {
                                List<GLDepartmentStore> gLDepartmentStores = glDepartmentsToAddIntoDb.FirstOrDefault(dpt => dpt.DepartmentName == departmentName).GLDepartmentStoresList.ToList();

                                //if (gLDepartmentStores.Any(dptStr => dptStr.GLCode == (fields.ElementAtOrDefault(0) ?? string.Empty).Trim() || dptStr.StoreName == (fields.ElementAtOrDefault(1) ?? string.Empty).Trim() + "," + (fields.ElementAtOrDefault(2) ?? string.Empty).Trim()))
                                //{
                                //    continue;
                                //}

                                gLDepartmentStores.Add(new GLDepartmentStore
                                                        {
                                                            GLCode = (fields.ElementAtOrDefault(0) ?? string.Empty).Trim(),//line,
                                                            StoreName = (fields.ElementAtOrDefault(1) ?? string.Empty).Trim() + "," + (fields.ElementAtOrDefault(2) ?? string.Empty).Trim() /*+ gLDepartmentStores.Count*/, // Washington, DC// !="" ? "":splitedStr[0],
                                                            Store3 = "Office Supplies"
                                });

                                glDepartmentsToAddIntoDb.FirstOrDefault(dpt => dpt.DepartmentName == departmentName).GLDepartmentStoresList = gLDepartmentStores.ToArray();
                            }
                        }
                    }
                    catch (Exception ex)
                    {
                        errorOnFiles.Add(Tuple.Create(true, fileName));
                        SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + " last correct data row at: " + glDepartmentsToAddIntoDb.Count + " <br />" + ex.Message, emailSubject);
                    }
                }

                #endregion

                #region Add NEW/UPDATED Departments

                //var test = glDepartments.ToArray();

                var _addGLDepartments = new AddGLDepartmentsRequest()
                {
                    WSKeyLevel = WSKeyLevelType.Client,
                    WS_Key = WS_Key,
                    GLDepartmentsList = glDepartmentsToAddIntoDb.ToArray()
                };

                if (glDepartmentsToAddIntoDb.Count != 0)
                {
                    try
                    {
                        var addGl = server.AddGLDepartmentsAsync(_addGLDepartments).GetAwaiter().GetResult();
                        var t1 = addGl.ErrorMessage;
                        var t2 = addGl.ExtensionData;
                        var t3 = addGl.Success;

                        glDepartmentsToAddIntoDb.ForEach(glDpt => glDpt.GLDepartmentStoresList.ToList().ForEach(glDptStr => log.WriteLine("Writing from file : " + savedfile + " into Database DepartmentName: " + glDpt.DepartmentName + " and the DepartmentStore values:( StoreName: " + glDptStr.StoreName + " GL Code: " + glDptStr.GLCode + " Store3: " + glDptStr.Store3 + " )")));

                        if (addGl.Success)
                        {
                            errorOnFiles.Add(Tuple.Create(false, fileName));
                            SendMailMessage("Succcess Insert GL Codes!!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage + "<br />" + addGl.ExtensionData, emailSubject);
                        }
                        else
                        {
                            errorOnFiles.Add(Tuple.Create(true, fileName));
                            SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage, emailSubject);
                        }
                    }
                    catch (Exception ex)
                    {
                        errorOnFiles.Add(Tuple.Create(true, fileName));
                        SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + "<br />" + ex.Message, emailSubject);
                    }
                }
                //string gl_ListEmail = "";
                //List<string> lsOrdersLog = new List<string>();

                #endregion
            }
            catch (Exception ex)
            {
                errorOnFiles.Add(Tuple.Create(true, fileName));

                log.WriteLine(ex.ToString());
                return false;
            }
            log.WriteLine("End of AddGLDepartments transaction");
            log.WriteLine("");

            return true;
        }

        #endregion
        
        #region TEST _ Add GL Departments USING Intersection between 2Ship and File

        //static bool AddGLDepartmentsFromCsvFile()
        //{
        //    log.WriteLine("Connecting to TwoShipWS.I2ShipServiceClient... ");
        //    log.WriteLine("");

        //    try
        //    {
        //        ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls12;
        //        I2ShipServiceClient server = new I2ShipServiceClient("Secured2ShipWSBinding_I2ShipService", instance_url);
        //        server.Endpoint.Binding.SendTimeout = new TimeSpan(0, 20, 0);
        //        server.Endpoint.Binding.OpenTimeout = new TimeSpan(0, 20, 0);
        //        server.Endpoint.Binding.CloseTimeout = new TimeSpan(0, 20, 0);
        //        server.Endpoint.Binding.ReceiveTimeout = new TimeSpan(0, 20, 0);

        //        List<GLDepartment> glDepartmentsFrom2Ship = new List<GLDepartment>();
        //        List<GLDepartmentToAdd> glDepartmentsFromFile = new List<GLDepartmentToAdd>();
        //        List<GLDepartmentToAdd> glDepartmentsToAddIntoDb = new List<GLDepartmentToAdd>();

        //        #region Get GL Departments from 2Ship


        //        var _getGLDepartments = new GetGLDepartmentsRequest()
        //        {
        //            WSKeyLevel = WSKeyLevelType.Client,
        //            WS_Key = WS_Key,
        //        };

        //        try
        //        {
        //            glDepartmentsFrom2Ship = server.GetGLDepartmentsAsync(_getGLDepartments).GetAwaiter().GetResult().GLDepartmentsList.ToList();
        //        }
        //        catch (Exception ex)
        //        {
        //            SendMailMessage("Exception at GET GL Departments from 2Ship using the WebService !!! Client ID=" + ClientId + "<br />" + ex.Message, emailSubject);
        //        }

        //        #endregion

        //        #region Get Data from Files

        //        string[] lines = File.ReadAllLines(localBackupFolder + savedfile);

        //        using (TextFieldParser parser = new TextFieldParser(new StringReader(string.Join(Environment.NewLine, lines))))
        //        {
        //            parser.TextFieldType = FieldType.Delimited;
        //            parser.SetDelimiters(","); // Change to " " if space-delimited
        //            parser.HasFieldsEnclosedInQuotes = true;

        //            try
        //            {
        //                bool isHeader = true;

        //                while (!parser.EndOfData)
        //                {
        //                    string[] fields = parser.ReadFields();
        //                    if (fields == null || fields.Length == 0)
        //                        continue;

        //                    if (isHeader)
        //                    {
        //                        isHeader = false;
        //                        continue;
        //                    }

        //                    string departmentName = (fields.ElementAtOrDefault(3) ?? string.Empty).Trim() + (string.IsNullOrWhiteSpace(fields.ElementAtOrDefault(4)) ? string.Empty : "-" + (fields.ElementAtOrDefault(4) ?? string.Empty).Trim());

        //                    if (string.IsNullOrEmpty(departmentName) || glDepartmentsFromFile.Any(dpt => dpt.DepartmentName == departmentName))
        //                        continue;

        //                    glDepartmentsFromFile.Add(new GLDepartmentToAdd()
        //                    {
        //                        DepartmentName = departmentName,

        //                        //1101 102 10000-10036 902
        //                        GLDepartmentStoresList = new GLDepartmentStore[]
        //                                     {
        //                                         new GLDepartmentStore()
        //                                         {
        //                                             GLCode = (fields.ElementAtOrDefault(0) ?? string.Empty).Trim(),//line,
        //                                             StoreName = (fields.ElementAtOrDefault(1) ?? string.Empty).Trim() + "," + (fields.ElementAtOrDefault(2) ?? string.Empty).Trim() , // Washington, DC// !="" ? "":splitedStr[0],
        //                                             Store3 = "Office Supplies" ,//!="" ? "" : splitedStr[1],
        //                                             //Store4 = fields[3] ,//!="" ? "" : splitedStr[2],
        //                                             //    Store5=splitedStr[1] ,//!="" ? "" : splitedStr[3]
        //                                         }
        //                                     }
        //                    });
        //                }
        //            }
        //            catch (Exception ex)
        //            {
        //                SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + " last correct data row at: " + glDepartmentsFromFile.Count + " <br />" + ex.Message, emailSubject);
        //            }
        //        }

        //        #endregion

        //        #region Add NEW/UPDATED Departments

        //        //var test = glDepartments.ToArray();

        //        var lookupFrom2Ship = glDepartmentsFrom2Ship.ToDictionary(dpt => dpt.DepartmentName, dpt => dpt);

        //        glDepartmentsToAddIntoDb = glDepartmentsFromFile.Where(fl => !lookupFrom2Ship.ContainsKey(fl.DepartmentName)
        //                                                                || !(lookupFrom2Ship[fl.DepartmentName].GLDepartmentStoresList.Select(glDpt => glDpt.GLCode + "|" + glDpt.StoreName + "|" + glDpt.Store3)
        //                                                                        .SequenceEqual(fl.GLDepartmentStoresList.Select(flDpt => flDpt.GLCode + "|" + flDpt.StoreName + "|" + flDpt.Store3)))).ToList();
        //        if (glDepartmentsToAddIntoDb.Count != 0)
        //        {
        //            var _addGLDepartments = new AddGLDepartmentsRequest()
        //            {
        //                WSKeyLevel = WSKeyLevelType.Client,
        //                WS_Key = WS_Key,
        //                GLDepartmentsList = glDepartmentsToAddIntoDb.ToArray()
        //            };
        //            try
        //            {
        //                var addGl = server.AddGLDepartmentsAsync(_addGLDepartments).GetAwaiter().GetResult();
        //                var t1 = addGl.ErrorMessage;
        //                var t2 = addGl.ExtensionData;
        //                var t3 = addGl.Success;
        //                if (addGl.Success)
        //                    SendMailMessage("Succcess Insert GL Codes!!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage + "<br />" + addGl.ExtensionData, emailSubject);
        //                else
        //                    SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage, emailSubject);
        //            }
        //            catch (Exception ex)
        //            {
        //                SendMailMessage("Exception Insert GL Codes!!! Client ID=" + ClientId + "<br />" + ex.Message, emailSubject);
        //            }
        //        }
        //        //string gl_ListEmail = "";
        //        //List<string> lsOrdersLog = new List<string>();

        //        #endregion
        //    }
        //    catch (Exception ex)
        //    {
        //        log.WriteLine(ex.ToString());
        //        return false;
        //    }
        //    log.WriteLine("End of AddGLDepartments transaction");
        //    log.WriteLine("");

        //    return true;
        //}

        #endregion

        #region Add Department/Matter Numbers USING Intersection between 2Ship and File

        static bool AddDepartmentsFromCsvFile(string fileName)
        {
            log.WriteLine("Connecting to TwoShipWS.I2ShipServiceClient... ");
            log.WriteLine("");

            try
            {
                ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls12;
                I2ShipServiceClient server = new I2ShipServiceClient("Secured2ShipWSBinding_I2ShipService", instance_url);
                server.Endpoint.Binding.SendTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.OpenTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.CloseTimeout = new TimeSpan(0, 20, 0);
                server.Endpoint.Binding.ReceiveTimeout = new TimeSpan(0, 20, 0);

                List<Department> departmentsFrom2Ship = new List<Department>();
                List<DepartmentToAdd> departmentsFromFile = new List<DepartmentToAdd>();
                List<DepartmentToAdd> departmentsToAddIntoDB = new List<DepartmentToAdd>();

                #region Get Departments From 2Ship

                var _getDepartments = new GetDepartmentsRequest()
                {                    
                    WSKeyLevel = WSKeyLevelType.Client,
                    WS_Key = WS_Key,
                };

                try
                {
                    departmentsFrom2Ship = server.GetDepartmentsAsync(_getDepartments).GetAwaiter().GetResult().DepartmentsList.ToList();
                }
                catch (Exception ex)
                {
                    errorOnFiles.Add(Tuple.Create(true, fileName));
                    SendMailMessage("Exception at GET Departments from 2Ship using the WebService !!! Client ID=" + ClientId + "<br />" + ex.Message, emailSubject);
                }

                #endregion

                #region Get Data from Files

                string[] lines = File.ReadAllLines(localBackupFolder + savedfile);

                using (TextFieldParser parser = new TextFieldParser(new StringReader(string.Join(Environment.NewLine, lines))))
                {
                    parser.TextFieldType = FieldType.Delimited;
                    parser.SetDelimiters(",");
                    parser.HasFieldsEnclosedInQuotes = true;

                    try
                    {
                        bool isHeader = true;

                        while (!parser.EndOfData)
                        {
                            string[] fields = parser.ReadFields();
                            if (fields == null || fields.Length == 0)
                                continue;

                            if (isHeader)
                            {
                                isHeader = false;
                                continue;
                            }

                            string code = (fields.ElementAtOrDefault(0) ?? string.Empty).Trim();

                            if (string.IsNullOrEmpty(code) || departmentsFromFile.Any(dpt => dpt.Code == code ))
                                continue;

                            departmentsFromFile.Add(new DepartmentToAdd()
                            {
                                Code = code,
                                Name = (fields.ElementAtOrDefault(1) ?? string.Empty).Trim()
                            });
                        }
                    }
                    catch (Exception ex)
                    {
                        errorOnFiles.Add(Tuple.Create(true, fileName));
                        SendMailMessage("Exception at Get Departments from Files !!! Client ID=" + ClientId + " last correct data row at: " + departmentsFromFile.Count + " <br />" + ex.Message, emailSubject);
                    }
                }

                #endregion

                #region Add NEW/UPDATED Departments                

                var lookupFrom2Ship = departmentsFrom2Ship.ToDictionary(dpt => dpt.Code, dpt => dpt);
                
                departmentsToAddIntoDB = departmentsFromFile.Where(fl => !lookupFrom2Ship.ContainsKey(fl.Code) || lookupFrom2Ship[fl.Code].Name != fl.Name).ToList();

                var _addDepartments = new AddDepartmentsRequest()
                {
                    WSKeyLevel = WSKeyLevelType.Client,
                    WS_Key = WS_Key,
                    DepartmentsList = departmentsToAddIntoDB.ToArray()
                };

                if (departmentsToAddIntoDB.Count != 0)
                {
                    try
                    {
                        var addGl = server.AddDepartmentsAsync(_addDepartments).GetAwaiter().GetResult();
                        var t1 = addGl.ErrorMessage;
                        var t2 = addGl.ExtensionData;
                        var t3 = addGl.Success;

                        departmentsToAddIntoDB.ForEach(dpt => log.WriteLine("Writing from file : " + savedfile + " into Database: " + (departmentsFrom2Ship.Any(dptDb => dptDb.Code == dpt.Code) == true ?
                                                                                "UPDATE for Code: " + dpt.Code + " OLD Name: " + departmentsFrom2Ship.FirstOrDefault(dptDb => dptDb.Code == dpt.Code).Name + " => Name: " + dpt.Name 
                                                                                :
                                                                                "INSERT NEW Code: " + dpt.Code + " Name: " + dpt.Name)));

                        if (addGl.Success)
                        {
                            errorOnFiles.Add(Tuple.Create(false, fileName));
                            SendMailMessage("Succcess Insert Departments !!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage + "<br />" + addGl.ExtensionData, emailSubject);
                        }
                        else
                        {
                            errorOnFiles.Add(Tuple.Create(true, fileName));
                            SendMailMessage("Exception Insert Departments !!! Client ID=" + ClientId + "<br />" + addGl.ErrorMessage, emailSubject);
                        }
                    }
                    catch (Exception ex)
                    {
                        errorOnFiles.Add(Tuple.Create(true, fileName));
                        SendMailMessage("Exception Insert Departments !!! Client ID=" + ClientId + "<br />" + ex.Message, emailSubject);
                    }
                }
                //string gl_ListEmail = "";
                //List<string> lsOrdersLog = new List<string>();

                #endregion
            }
            catch (Exception ex)
            {
                errorOnFiles.Add(Tuple.Create(true, fileName));

                log.WriteLine(ex.ToString());
                return false;
            }
            log.WriteLine("End of AddGLDepartments transaction");
            log.WriteLine("");

            return true;
        }

        #endregion

        static void WriteToLogs(int clientId, string responseString)
        {
            if (!File.Exists(exePath + "\\Logs\\Logs.txt"))
            {
                log = new StreamWriter(exePath + "\\Logs\\Logs.txt");
            }
            else
            {
                log = File.AppendText(exePath + "\\Logs\\Logs.txt");
            }
            log.WriteLine("Transaction Date : " + System.DateTime.Now);
            log.WriteLine("Exeption, Client# " + clientId + ". ");
            log.WriteLine(responseString);
            log.WriteLine("------------------------------------------------------------------------");
            log.WriteLine("");
            log.Close();
        }
        static void WriteToLogs(int clientId, int ordersQty, List<string> ordersList)
        {

            if (!File.Exists(exePath + "\\Logs\\Logs.txt"))
            {
                log = new StreamWriter(exePath + "\\Logs\\Logs.txt");
            }
            else
            {
                log = File.AppendText(exePath + "\\Logs\\Logs.txt");
            }
            log.WriteLine("Transaction Date : " + System.DateTime.Now);
            log.WriteLine("Deleted " + ordersQty + " orders from OnHold, Client# " + clientId + ". ");
            log.WriteLine("Order Numbers: ");
            foreach (string str in ordersList)
            {
                log.WriteLine(str);
            }
            log.WriteLine("");
            log.WriteLine("------------------------------------------------------------------------");
            log.WriteLine("");
            log.Close();
        }
      

        //public DataTable GetDTfromExel(string filename, string SheetName, string outTableName)
        //{
        //    try
        //    {
        //        string Con = @"Provider=Microsoft.Jet.OLEDB.4.0;" +
        //                    @"Data Source=" + filename + ";" +
        //                    @"Extended Properties=" + Convert.ToChar(34).ToString() +
        //                    @"Excel 8.0;" + "Imex=2;" + "HDR=Yes;" + Convert.ToChar(34).ToString();
        //        OleDbConnection oleConn = new OleDbConnection(Con);
        //        oleConn.Open();
        //        OleDbCommand oleCmdSelect = new OleDbCommand();
        //        oleCmdSelect = new OleDbCommand(
        //                @"SELECT * FROM ["
        //                + SheetName
        //                + "$" + "]", oleConn);
        //        OleDbDataAdapter oleAdapter = new OleDbDataAdapter();
        //        oleAdapter.SelectCommand = oleCmdSelect;
        //        DataTable dt = new DataTable(outTableName);
        //        oleAdapter.FillSchema(dt, SchemaType.Source);
        //        oleAdapter.Fill(dt);
        //        oleCmdSelect.Dispose();
        //        oleCmdSelect = null;
        //        oleAdapter.Dispose();
        //        oleAdapter = null;
        //        oleConn.Dispose();
        //        oleConn = null;
        //        return dt;
        //    }
        //    catch (Exception ex)
        //    {
        //        throw ex;
        //    }
        //}
       
        public static DataTable GetDataFromFile(string csvPath)
        {
            DataTable importedData = new DataTable();

            try
            {
                using (StreamReader sr = new StreamReader(csvPath))
                {
                    string header = sr.ReadLine();
                    if (string.IsNullOrEmpty(header))
                    {
                        SendMailMessage("no file data IsNullOrEmpty", "Exception! - " + emailSubject);
                        MessageBox.Show("no file data IsNullOrEmpty");
                        return null;
                    }
                    string[] headerColumns = header.Split(',');
                    foreach (string headerColumn in headerColumns)
                    {
                        importedData.Columns.Add(headerColumn);
                    }
                    while (!sr.EndOfStream)
                    {
                        string line = sr.ReadLine();
                        if (string.IsNullOrEmpty(line)) continue;
                        string[] fields = line.Split(',');
                        DataRow importedRow = importedData.NewRow();

                        for (int i = 0; i < fields.Count(); i++)
                        {
                            importedRow[i] = fields[i];
                        }

                        importedData.Rows.Add(importedRow);

                    }
                }
            }
            catch (Exception e)
            {
                SendMailMessage("The file contains wrong data      " + e.ToString(), "### Exception! - " + emailSubject);
                Console.WriteLine("the file could not be read:");
                Console.WriteLine(e.Message);
            }
            return importedData;
        }

        public static bool CheckIfRemoteFileExists(SftpClient sftpClient, string remoteFolderName, string remotefileName)
        {
            bool isFileExists = sftpClient
                                .ListDirectory(remoteFolderName)
                                .Any(
                                        f => f.IsRegularFile &&
                                        f.Name.ToLower() == remotefileName.ToLower()
                                    );
            return isFileExists;
        }



      
        static void SendMailMessage(string eBody, string eSubject)
        {
            string[] emails = { "olga.hazan@2ship.com", "olga.hazan@gmail.com" };//

            for (int i = 0; i < emails.Length; i++)
            {
                MailMessage mmessage = null;
                mmessage = new MailMessage(new MailAddress("olga.hazan@2ship.com"), new MailAddress(emails[i]));                

                mmessage.Subject = eSubject;
                mmessage.Body = eBody;

                mmessage.IsBodyHtml = true;
                mmessage.BodyEncoding = System.Text.Encoding.UTF8;
                mmessage.SubjectEncoding = System.Text.Encoding.UTF8;

                //          < add key = "SMTP_Server" value = "smtp.sendgrid.net" />
                //          < add key = "SMTP_Port" value = "587" />
                //          < add key = "SMTP_SSL" value = "true" />         
                //          < add key = "SMTP_User" value = "apikey" />          
                //          < add key = "SMTP_Password" value = "" />              
                //          < add key = "SMTP_Disabled" value = "false" />                 
                //          < add key = "ErrorsEmail" value = "lg8support@2ship.com" />
                SmtpClient smtp = new SmtpClient(ConfigurationManager.AppSettings["SMTP_Server"], Convert.ToInt32(ConfigurationManager.AppSettings["SMTP_Port"]));//"smtp.sendgrid.net", 587);// ;
                smtp.Credentials = new System.Net.NetworkCredential(ConfigurationManager.AppSettings["SMTP_User"], ConfigurationManager.AppSettings["SMTP_Password"]);//"apikey", "");
                smtp.EnableSsl = false;

                smtp.Timeout = 5 * 1000;
                smtp.Send(mmessage);
            }

        }// end of SendMailMessage()


        //public static bool InsertIntoDbDepartmentsFromTxtFile()
        //{
        //    bool result = true;
        //    DepartmentToAdd dept = new DepartmentToAdd();
        //    List<DepartmentToAdd> depts = new List<DepartmentToAdd>();
        //    string str = "";
        //    //Add default department name/code
        //    dept = new DepartmentToAdd
        //    {
        //        Code = "000000 Personal Mail",
        //        Name = "000000 Personal Mail"
        //    };
        //    depts.Add(dept);
        //    StreamReader sr = new StreamReader(localBackupFolder + savedfile, Encoding.Default);
        //    while (!sr.EndOfStream)
        //    {
        //        string line = sr.ReadLine().ToString().Trim().TrimStart(new Char[] { '0' });
        //        StringBuilder alldigits = new StringBuilder();
        //        StringBuilder allcharacters = new StringBuilder();
        //        int i;
        //        for (i = 0; i < line.Length; i++)
        //        {
        //            if (Char.IsDigit(line[i]))
        //                alldigits.Append(line[i]);
        //            else
        //                break;
        //        }
        //        string Name = alldigits.ToString().Substring(0, 6);

        //        for (int j = i; j < line.Length; j++)
        //        {
        //            allcharacters.Append(line[j]);
        //        }

        //        string ID = Name.ToString() + " - " + allcharacters.ToString();// cut off if str > 50 chars

        //        int dd = ID.Length;
        //        if (ID.Length > 49)
        //            ID = ID.Substring(0, 49);
        //        dept = new DepartmentToAdd
        //        {
        //            Code = ID,
        //            Name = Name
        //        };
        //        depts.Add(dept);
        //        counttransactions++;
        //    }//while  
        //    ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls | SecurityProtocolType.Tls11 | SecurityProtocolType.Tls12;
        //    using (I2ShipServiceClient ws = new I2ShipServiceClient())
        //    {
        //        AddDepartmentsRequest addReq = new AddDepartmentsRequest();
        //        if (WSKeyLevel == "User")
        //        {
        //            addReq = new AddDepartmentsRequest
        //            {
        //                DepartmentsList = depts.ToArray(),
        //                WS_Key = WS_Key,
        //                WSKeyLevel = WSKeyLevelType.User
        //            };
        //        }
        //        else
        //        {
        //            addReq = new AddDepartmentsRequest
        //            {
        //                DepartmentsList = depts.ToArray(),
        //                WS_Key = WS_Key,
        //                WSKeyLevel = WSKeyLevelType.Client
        //            };
        //        }
        //        var addResponse = ws.AddDepartments(addReq);
        //        var res = addResponse;
        //        //  str = addResponse.ErrorMessage.ToString();

        //    }

        //    SendMailMessage("uploaded counttransactions : " + counttransactions + "\r\n" + "<br>" + "\r\n" + "<br>" + " , Error : " + "\r\n" + str, "Import Departments");
        //    File.AppendAllText(logpath, DateTime.Now.ToString("MM/dd/yyyy hh:mm tt") + " Uploaded counttransactions : " + counttransactions + "\r\n" + " , Error : " + str + "\r\n");
        //    counttransactions = 0;
        //    return result;
        //}//InsertIntoDbDepartmentsFromTxtFile()


        public class IdName
        {
            public int IdR { get; set; }
            public string Id { get; set; }
            public override string ToString()
            {
                return "IdR: " + IdR + ", Id: " + Id;
            }
        }


    }//class
     //GLDepartmentsList = new GLDepartmentToAdd[] {
     //    new GLDepartmentToAdd()
     //    {
     //         DepartmentName="",
     //         GLDepartmentStoresList= new GLDepartmentStore[]
     //         {
     //              new GLDepartmentStore()
     //              {
     //                  GLCode="3334"
     //                                ,
     //              StoreName="sss"}
     //         }
     //    },
     //    new GLDepartmentToAdd()
     //    {
     //    }
     //Gldepartmentstoreslist gldepartmentstoreslist = new Gldepartmentstoreslist();
     //Gldepartmentstoreslist gldepartmentstoreslist = new Gldepartmentstoreslist();
     //Gldepartmentslist gldepartmentslist = new Gldepartmentslist()
     //{  
     //        DepartmentName = "deppp",
     //        GLDepartmentStoresList = new Gldepartmentstoreslist()
     //        {

    //               GLCode="77778",
    //              StoreName="st name"

    //       }

    //};
    // using (SqlConnection conn = new SqlConnection("Data Source = ec2-35-182-185-122.ca-central-1.compute.amazonaws.com,1433; Initial Catalog = Clients; Persist Security Info = True; User ID = 2ShipWeb; Password = nx6125lg8"))

    //using (SqlConnection conn = new SqlConnection(connectionStringBETA))
    //{
    //    SqlTransaction trans = null;
    //    SqlCommand cmd = new SqlCommand();
    //    conn.Open();

    //    trans = conn.BeginTransaction();
    //    string invalidrecords = "<br />" + "<br />" + "Execute Insert Employee Query FAILED for :" + "<br />";
    //    bool invalidrecordsStatus = false;

    //    int executed = 0, totalrecipients = 0;
    //    if (goodListEmployee.Count == 0)
    //        return false;
    //    try
    //    {

    //        //1- get department Id list
    //        DeleteGLDepartments();



    //        SqlCommand cmddepartments = new SqlCommand("SELECT DepartmentID FROM [ShipM8].[dbo].[Department]  where [ClientID]=" + ClientId + "[UserID]=" + 0, conn);
    //        SqlDataReader data = cmd.ExecuteReader();
    //        List<string> depIDs = new List<string>();

    //        while (data.Read())
    //        {
    //            string _id = data["DepartmentID"].ToString();
    //            depIDs.Add(_id);
    //        }

    //        //SqlCommand cmd1 = new SqlCommand("Select * from [dbo].[Department]  ");
    //        //var  depIds = cmd1.Where(d => d.ClientID == ClientId && d.UserID == 0).ToList().OrderBy(c => c.DepartmentName);

    //        //cmd = new SqlCommand();
    //        //2- delete from  [dbo].[Department_Store] where DepartmentID=
    //        for (int i = 0; i < depIDs.Count; i++)
    //        {
    //            cmd = new SqlCommand("DELETE FROM [ShipM8].[dbo].[Department_Store] where DepartmentID=" + depIDs[i], conn, trans);
    //            cmd.Transaction = trans;
    //            cmd.ExecuteNonQuery();
    //        }

    //        cmd = new SqlCommand("INSERT INTO [ShipM8].[dbo].[O_Employee]  ([Client]    " +
    //            "  ,[Name]      ,[Tel]        ,[Email]         ,[Building]      ,[Flor]        ,[DeskNumber]) " +
    //                   "VALUES (@Client,@Name,@Tel,@Email,@Building,@Flor,@DeskNumber) ", conn, trans);

    //        cmd.Parameters.Add("@Client", SqlDbType.Int);
    //        cmd.Parameters.Add("@Name", SqlDbType.VarChar, 256);
    //        cmd.Parameters.Add("@Tel", SqlDbType.VarChar, 50);
    //        cmd.Parameters.Add("@Email", SqlDbType.VarChar, 100);
    //        cmd.Parameters.Add("@Building", SqlDbType.VarChar, 256);
    //        cmd.Parameters.Add("@Flor", SqlDbType.VarChar, 100);
    //        cmd.Parameters.Add("@DeskNumber", SqlDbType.VarChar, 256);

    //        foreach (Employee item in goodListEmployee)
    //        {
    //            cmd.Parameters["@Client"].Value = Convert.ToInt32(ClientId);
    //            cmd.Parameters["@Name"].Value = item.Name.ToString();
    //            cmd.Parameters["@Tel"].Value = item.Tel.ToString();
    //            cmd.Parameters["@Email"].Value = item.Email.ToString();
    //            cmd.Parameters["@Building"].Value = item.Building.ToString();
    //            cmd.Parameters["@Flor"].Value = item.Flor.ToString();

    //            cmd.Parameters["@DeskNumber"].Value = item.DeskNumber.ToString();



    //            cmd.Transaction = trans;
    //            totalrecipients++;
    //            int res = cmd.ExecuteNonQuery();
    //            if (res == 0)
    //            {
    //                responseString += " " + "   Line: " + totalrows + "   ClientID = " + ClientId + " wrong data in employee Id= " + item.Id + "<br />";
    //            }
    //            else executed++;
    //        }
    //        trans.Commit();


    //        SendMailMessage(" Client ID=" + ClientId + "<br />" + "  Valid to insert Recipients - " + countInsert + " Total rows in the file - " + totalrecipients + "<br />", emailSubject);

    //    }
    //    catch (Exception ex)
    //    {
    //        trans.Rollback();
    //        SendMailMessage("Import failed " + "   " + ex.ToString(), "Exception! - " + emailSubject);
    //    }
    //}
}//namespace

