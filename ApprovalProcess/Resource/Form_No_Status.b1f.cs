using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace ApprovalProcess.Resource
{
    [FormAttribute("ApprovalProcess.Resource.Form_No_Status", "Resource/Form_No_Status.b1f")]
    class Form_No_Status : UserFormBase
    {
        public Form_No_Status()
        {
            
        }

        private SAPbouiCOM.Matrix MTX01,MTX02;
        private SAPbouiCOM.Button Add, cancel;
        private SAPbouiCOM.Button Button1;
        public override void OnInitializeComponent()
        {
            this.MTX01 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX01").Specific));
            this.MTX01.LinkPressedAfter += new SAPbouiCOM._IMatrixEvents_LinkPressedAfterEventHandler(this.MTX01_LinkPressedAfter);
            this.MTX01.ClickAfter += new SAPbouiCOM._IMatrixEvents_ClickAfterEventHandler(this.MTX01_ClickAfter);
            this.MTX02 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX02").Specific));
            this.Add = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Add.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.Add_PressedAfter);
            this.Add.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Add_PressedBefore);
            this.cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }




        internal static void LoadData(string CBNDCTN, string CBDCMNTAPV, string CBDCNAPV, string ETOFROM, string ETOTO, string ETAFROM, string ETATO, string ETTFROM, string ETTTO, string ETRFROM, string ETRTO, string tableFilter)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLS");
                oform.Freeze(true);

                // --- Matrix ---
                SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
                SAPbouiCOM.Matrix MTX02 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX02").Specific;

               
                // --- DBDataSources Master ---
                SAPbouiCOM.DBDataSource DBMaster = oform.DataSources.DBDataSources.Item("@FIL_DH_APPDECSN");
                SAPbouiCOM.DBDataSource DBDocType = oform.DataSources.DBDataSources.Item("OUTB");
                SAPbouiCOM.DBDataSource DBOrginator = oform.DataSources.DBDataSources.Item("OUSR");
                SAPbouiCOM.DBDataSource DBAuthorizer = oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT");
                SAPbouiCOM.DBDataSource DbBp = oform.DataSources.DBDataSources.Item("OCRD");

                // --- DBDataSources Details ---
                SAPbouiCOM.DBDataSource DBDetailsMenu = oform.DataSources.DBDataSources.Item("OUTB");
                SAPbouiCOM.DBDataSource DBDetailsStage = oform.DataSources.DBDataSources.Item("OWST");
                SAPbouiCOM.DBDataSource DBDetailsUser = oform.DataSources.DBDataSources.Item("OUSR");
                SAPbouiCOM.DBDataSource DBDetailsStatus = oform.DataSources.DBDataSources.Item("@FIL_DR_APPDECSN");

                SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                // --- Load Master Data ---
                DBMaster.Clear(); DBDocType.Clear(); DBOrginator.Clear(); DBAuthorizer.Clear();

                 rSet.DoQuery($"CALL GET_APPROVALS_MASTER_LIST ('{CBNDCTN}','{CBDCMNTAPV}','{CBDCNAPV}','{ETOFROM}','{ETOTO}','{ETAFROM}','{ETATO}','{ETTFROM}','{ETTTO}','{ETRFROM}','{ETRTO}',{tableFilter})");
              //  rSet.DoQuery($"CALL GET_APPROVALS_MASTER_LIST ('{CBNDCTN}','{CBDCMNTAPV}','{CBDCNAPV}',{tableFilter})");
                rSet.MoveFirst();

                for (int i = 0; i < rSet.RecordCount; i++)
                {
                    if (i >= DBMaster.Size) DBMaster.InsertRecord(i);
                    if (i >= DbBp.Size) DbBp.InsertRecord(i);
                    if (i >= DBDocType.Size) DBDocType.InsertRecord(i);
                    if (i >= DBOrginator.Size) DBOrginator.InsertRecord(i);
                    if (i >= DBAuthorizer.Size) DBAuthorizer.InsertRecord(i);
                    if (i >= DBDetailsStatus.Size) DBDetailsStatus.InsertRecord(i);

                    DBDetailsStatus.SetValue("DocEntry", i, rSet.Fields.Item("DocEntry").Value?.ToString() ?? "");
                    DBDocType.SetValue("TableName", i, rSet.Fields.Item("DocumentType").Value?.ToString() ?? "");
                    DBDocType.SetValue("Descr", i, rSet.Fields.Item("DocumentNo").Value?.ToString() ?? "");
                    DBOrginator.SetValue("USER_CODE", i, rSet.Fields.Item("Orginator").Value?.ToString() ?? "");
                    DBMaster.SetValue("Creator", i, rSet.Fields.Item("Authorizer").Value?.ToString() ?? "");
                    DBAuthorizer.SetValue("Name", i, rSet.Fields.Item("Templete").Value?.ToString() ?? "");
                    DBMaster.SetValue("U_STATUS", i, rSet.Fields.Item("Status").Value?.ToString() ?? "");
                    DbBp.SetValue("CreditLine", i, rSet.Fields.Item("CreditLine").Value?.ToString() ?? "");
                    DbBp.SetValue("Balance", i, rSet.Fields.Item("Exceeded").Value?.ToString() ?? "");

                    rSet.MoveNext();
                }

                MTX01.LoadFromDataSource();
                MTX01.AutoResizeColumns();



                oform.Freeze(false);
            }
            catch (Exception ex)
            {

            }
        }

        private void MTX01_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);

            oform.Freeze(true);
            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;

            if (pVal.Row > 0)
            {
                string colUID = pVal.ColUID; // Column UID of clicked cell
                int row = pVal.Row;

                SAPbouiCOM.EditText CLDOCENTRY = (SAPbouiCOM.EditText)MTX01.GetCellSpecific("CLDOCENTRY", row);
                SAPbouiCOM.EditText CLDOCTYPE = (SAPbouiCOM.EditText)MTX01.GetCellSpecific("CLDOCTYPE", row);
                SAPbouiCOM.EditText CLATHRZR = (SAPbouiCOM.EditText)MTX01.GetCellSpecific("CLATHRZR", row);

                string DocEntry = CLDOCENTRY.Value;
                string DocType = CLDOCTYPE.Value;
                string Authorizer = Application.SBO_Application.Company.UserName;

                // --- DBDataSources Details ---
                SAPbouiCOM.DBDataSource DBDetailsMenu = oform.DataSources.DBDataSources.Item("OUTB");
                SAPbouiCOM.DBDataSource DBDetailsStage = oform.DataSources.DBDataSources.Item("OWST");
                SAPbouiCOM.DBDataSource DBDetailsUser = oform.DataSources.DBDataSources.Item("OUSR");
                SAPbouiCOM.DBDataSource DBDetailsStatus = oform.DataSources.DBDataSources.Item("@FIL_DR_APPDECSN");

                SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

                rSet.DoQuery($"CALL GET_APPROVALS_DETAILS_LIST('{DocEntry}', '{DocType}', '{Authorizer}')");
                rSet.MoveFirst();
                List<string> statusList = new List<string>();
                DBDetailsMenu.Clear();
                DBDetailsStage.Clear();
                DBDetailsUser.Clear();
                DBDetailsStatus.Clear();

                string mainStatus = "";
                if (rSet.RecordCount > 0)
                {
                    mainStatus = rSet.Fields.Item("MainStatus").Value?.ToString() ?? "";
                }

                for (int i = 0; i < rSet.RecordCount; i++)
                {

                    DBDetailsMenu.InsertRecord(i);
                    DBDetailsStage.InsertRecord(i);
                    DBDetailsUser.InsertRecord(i);
                    DBDetailsStatus.InsertRecord(i);

                    DBDetailsStage.SetValue("WstCode", i, rSet.Fields.Item("WstCode").Value?.ToString() ?? "");
                    DBDetailsStatus.SetValue("DocEntry", i, rSet.Fields.Item("AprvlDocKey").Value?.ToString() ?? "");
                    DBDetailsMenu.SetValue("UsedInObj", i, rSet.Fields.Item("Menu").Value?.ToString() ?? "");
                    DBDetailsStage.SetValue("Name", i, rSet.Fields.Item("Stage").Value?.ToString() ?? "");
                    DBDetailsUser.SetValue("USER_CODE", i, rSet.Fields.Item("Authorizer").Value?.ToString() ?? "");
                    DBDetailsStatus.SetValue("U_STATUS", i, rSet.Fields.Item("Status").Value?.ToString() ?? "");
                    DBDetailsStatus.SetValue("U_REMARKS", i, rSet.Fields.Item("Remarks").Value?.ToString() ?? "");
                    statusList.Add(rSet.Fields.Item("Status").Value?.ToString() ?? "");
                    rSet.MoveNext();
                }


                MTX02.LoadFromDataSource();

                SAPbouiCOM.CommonSetting common = MTX02.CommonSetting;


                for (int i = 1; i <= MTX02.RowCount; i++)
                {
                    string Currentstatus = statusList[i - 1];
                    if (Currentstatus == "A" || mainStatus == "R")
                    {
                        common.SetCellEditable(i, MTX02.Columns.Count - 4, false);
                        common.SetCellEditable(i, MTX02.Columns.Count - 1, false);
                    }
                    else
                    {
                        common.SetCellEditable(i, MTX02.Columns.Count - 4, true);
                        common.SetCellEditable(i, MTX02.Columns.Count - 1, true);
                    }
                }


                string qsTr = "SELECT TOP 1 \"VisOrder\", \"U_STAGEID\" AS \"Stage\", \"U_STATUS\" AS \"Status\" " +
                                "FROM \"@FIL_DR_APPDECSN\" WHERE \"DocEntry\" = '" + DocEntry + "' " +
                                "AND \"VisOrder\" = (SELECT MIN(\"VisOrder\") FROM \"@FIL_DR_APPDECSN\" WHERE \"DocEntry\" = '" + DocEntry + "' AND \"U_STATUS\" = 'P') ORDER BY \"VisOrder\"";
                rSet.DoQuery(qsTr);
                rSet.MoveFirst();


                for (int rows = 1; rows <= rSet.RecordCount; rows++)
                {

                    SAPbouiCOM.EditText colWst = (SAPbouiCOM.EditText)MTX02.Columns.Item("CLWSTCODE").Cells.Item(rows).Specific;
                    string wstCodes = colWst.Value?.ToString() ?? "";
                    string status = rSet.Fields.Item("Status").Value?.ToString() ?? "";
                    string Code = rSet.Fields.Item("Stage").Value?.ToString() ?? "";
                    if (status == "P" && Code == wstCodes && mainStatus != "R")
                    {
                        common.SetCellEditable(rows, MTX02.Columns.Count - 4, true);
                        common.SetCellEditable(rows, MTX02.Columns.Count - 1, true);
                    }


                    else
                    {
                        common.SetCellEditable(rows, MTX02.Columns.Count - 4, false);
                        common.SetCellEditable(rows, MTX02.Columns.Count - 1, false);
                    }

                    rSet.MoveNext();
                }

                MTX02.AutoResizeColumns();
            }

            
            oform.Freeze(false);

        }

        private void Add_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbobsCOM.Recordset rSet1 = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbobsCOM.Recordset rMin = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbobsCOM.Recordset rQuery = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
          //  oform.Freeze(true);
            SAPbouiCOM.Matrix MTX02 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX02").Specific;

            SAPbouiCOM.EditText CLDOCENTRY = (SAPbouiCOM.EditText)MTX02.GetCellSpecific("CLDOCENTRY", 1);
            string docEntry = CLDOCENTRY.Value;

            SAPbouiCOM.EditText CLWSTCODE = (SAPbouiCOM.EditText)MTX02.GetCellSpecific("CLWSTCODE", 1);
            string WstCode = CLWSTCODE.Value;

            SAPbouiCOM.ComboBox CLAns = (SAPbouiCOM.ComboBox)MTX02.GetCellSpecific("CLANS", 1);
            string Answer = CLAns.Value;

            SAPbouiCOM.EditText CLRMKS = (SAPbouiCOM.EditText)MTX02.GetCellSpecific("CLRMKS", 1);
            string Remarks = CLRMKS.Value;


            string qsTr = $"SELECT \"DocEntry\",\"VisOrder\",\"U_STAGEID\",\"U_STATUS\" " +
                          $"FROM \"@FIL_DR_APPDECSN\" " +
                          $"WHERE \"DocEntry\" = {docEntry} AND \"U_STAGEID\" = '{WstCode}'";

            rSet1.DoQuery(qsTr);

            if (rSet1.RecordCount == 1)
            {
                rSet1.MoveFirst();
                int currentVisOrder = Convert.ToInt32(rSet1.Fields.Item("VisOrder").Value);

                string updateStage = $"UPDATE \"@FIL_DR_APPDECSN\" SET \"U_STATUS\" = '{Answer}', \"U_DESCNDT\" = '{DateTime.Now:yyyy-MM-dd}',\"U_REMARKS\" = '{Remarks}' " +
                                        $"WHERE \"DocEntry\" = {docEntry} AND \"U_STAGEID\" = '{WstCode}'";
                rSet1.DoQuery(updateStage);

                string updateSubStage = $"UPDATE \"@FIL_DR_APPDECSS\" SET \"U_STATUS\" =  '{Answer}' " +
                                        $"WHERE \"DocEntry\" = {docEntry} AND \"U_STAGEID\" = '{WstCode}'";
                rSet1.DoQuery(updateSubStage);


                string qMin = $"SELECT MIN(\"VisOrder\") AS \"MinOrder\" " +
                                $"FROM \"@FIL_DR_APPDECSN\" " +
                                $"WHERE \"DocEntry\" = {docEntry} AND \"U_STATUS\" = 'P'";
                rMin.DoQuery(qMin);

                //For Message Start
                string ApprovedStaged = $"Select T1.\"LineId\",T3.\"USER_CODE\" As \"Creator\",T1.\"U_STAGEID\",T2.\"USER_CODE\" As \"Approvar\",T4.\"DocNum\",T1.\"U_STATUS\" " +
                        "From \"@FIL_DH_APPDECSN\" T0 " +
                        "Inner join \"@FIL_DR_APPDECSN\" T1 on T1.\"DocEntry\" = T0.\"DocEntry\" " +
                        "Inner Join \"OUSR\" T2 ON T2.\"USERID\" = T1.\"U_USERID\" " +
                        "Inner Join \"OUSR\" T3 ON T3.\"USERID\" = T0.\"U_OWNERID\" " +
                        "Inner join \"@FIL_DH_DELRSCHD\" T4 On T4.\"DocEntry\" = T0.\"U_DOCENTRY\" " +
                        $"Where T0.\"DocEntry\" = {docEntry} " +
                        "Order By T1.\"LineId\";";

                rSet1.DoQuery(ApprovedStaged);



                string selectedCreator = "";
                string selectedApprovar = "";
                string selectedDocNum = "";
                bool foundPending = false;

                while (!rSet1.EoF)
                {
                    string Creator = Convert.ToString(rSet1.Fields.Item("Creator").Value);
                    string Approvar = Convert.ToString(rSet1.Fields.Item("Approvar").Value);
                    string DocNum = Convert.ToString(rSet1.Fields.Item("DocNum").Value);
                    string Status = Convert.ToString(rSet1.Fields.Item("U_STATUS").Value);


                    if (Status == "R")
                    {
                        selectedCreator = Creator;
                        selectedDocNum = DocNum;

                        SAPbobsCOM.CompanyService cmpSrv = Global.oComp.GetCompanyService();
                        var msgSrv = (SAPbobsCOM.MessagesService)cmpSrv.GetBusinessService(SAPbobsCOM.ServiceTypes.MessagesService);

                        var msg = (SAPbobsCOM.Message)msgSrv.GetDataInterface(SAPbobsCOM.MessagesServiceDataInterfaces.msdiMessage);

                        msg.Subject = "Request for Approving Document Generation";
                        msg.Text = $"Delivery Schedule Rejected from Custom Form. DocNum: {Convert.ToString(DocNum)}  and User: {Convert.ToString(selectedCreator)}";
                        msg.Priority = SAPbobsCOM.BoMsgPriorities.pr_High;

                        var rcps = msg.RecipientCollection;
                        var r = rcps.Add();
                        r.UserType = SAPbobsCOM.BoMsgRcpTypes.rt_InternalUser;
                        r.UserCode = selectedCreator;
                        r.SendInternal = SAPbobsCOM.BoYesNoEnum.tYES;

                        msgSrv.SendMessage(msg);

                        break;
                    }


                    if (!foundPending && Status != "A")
                    {
                        selectedApprovar = Approvar;
                        selectedDocNum = DocNum;
                        foundPending = true;

                        SAPbobsCOM.CompanyService cmpSrv = Global.oComp.GetCompanyService();
                        var msgSrv = (SAPbobsCOM.MessagesService)cmpSrv.GetBusinessService(SAPbobsCOM.ServiceTypes.MessagesService);

                        var msg = (SAPbobsCOM.Message)msgSrv.GetDataInterface(SAPbobsCOM.MessagesServiceDataInterfaces.msdiMessage);

                        msg.Subject = "Request for Approving Document Generation";
                        msg.Text = $"Delivery Schedule Approved from Custom Form. DocNum: {Convert.ToString(DocNum)}  and User: {Convert.ToString(selectedApprovar)}";
                        msg.Priority = SAPbobsCOM.BoMsgPriorities.pr_High;

                        var rcps = msg.RecipientCollection;
                        var r = rcps.Add();
                        r.UserType = SAPbobsCOM.BoMsgRcpTypes.rt_InternalUser;
                        r.UserCode = selectedApprovar;
                        r.SendInternal = SAPbobsCOM.BoYesNoEnum.tYES;

                        msgSrv.SendMessage(msg);
                        break;

                    }

                    rSet1.MoveNext();
                }


                //For Message End

                int minVisOrder = Convert.ToInt32(rMin.Fields.Item("MinOrder").Value);

                if (minVisOrder != rSet1.RecordCount)
                {
                    string visQuery = $"SELECT \"VisOrder\",\"U_STAGEID\" " +
                                        $"FROM \"@FIL_DR_APPDECSN\" " +
                                        $"WHERE \"DocEntry\" = {docEntry} AND \"VisOrder\" = {minVisOrder}";
                    rQuery.DoQuery(visQuery);

                    string nextStage = rQuery.Fields.Item("U_STAGEID").Value.ToString();

                    string msUpdate = $"UPDATE \"@FIL_DH_APPDECSN\" SET \"U_CURSTAGE\" = '{nextStage}' " +
                                        $"WHERE \"DocEntry\" = {docEntry}";
                    rSet1.DoQuery(msUpdate);
                }

                string countQry = $"SELECT COUNT(*) AS TotalCount, " +
                                    $"SUM(CASE WHEN \"U_STATUS\" =  '{Answer}' THEN 1 ELSE 0 END) AS ApprovedCount " +
                                    $"FROM \"@FIL_DR_APPDECSN\" " +
                                    $"WHERE \"DocEntry\" = {docEntry}";
                rSet1.DoQuery(countQry);

                int totalCount = Convert.ToInt32(rSet1.Fields.Item("TotalCount").Value);
                int approvedCount = Convert.ToInt32(rSet1.Fields.Item("ApprovedCount").Value);

                if (totalCount > 0 && totalCount == approvedCount || Answer == "R")
                {

                    string aprvdDecision = $"UPDATE \"@FIL_DH_APPDECSN\" SET \"U_STATUS\" = '{Answer}' WHERE \"DocEntry\" = {docEntry}";
                    rSet1.DoQuery(aprvdDecision);


                    string tableName = "SELECT T1.\"TableName\" FROM \"@FIL_DH_APPDECSN\" T0 " +
                                        "INNER JOIN \"OUTB\" T1 ON T1.\"UsedInObj\" = T0.\"U_OBJTYPE\" " +
                                        "WHERE T0.\"DocEntry\" = " + docEntry + " AND T1.\"TblNum\" IN (25)";

                    rSet1.DoQuery(tableName);
                    string targetTable = "@" + rSet1.Fields.Item(0).Value.ToString();

                    string aprvdLc = "UPDATE T1 SET T1.\"U_APRVSTTS\" = '" + Answer + "' " +
                                        "FROM \"@FIL_DH_APPDECSN\" T0 " +
                                        "INNER JOIN \"" + targetTable + "\" T1 ON T1.\"DocEntry\" = T0.\"U_DOCENTRY\" " +
                                        "WHERE T0.\"DocEntry\" = " + docEntry;

                    rSet1.DoQuery(aprvdLc);
                }
                
            }

            //oform.Freeze(false);

        }

        private void MTX01_LinkPressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oForms = Application.SBO_Application.Forms.Item(pVal.FormUID);
            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oForms.Items.Item("MTX01").Specific;

           
            int rowIndex = pVal.Row;
            string docNum = ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLDOCNUM").Cells.Item(rowIndex).Specific).Value;
            Application.SBO_Application.ActivateMenuItem("MN_DELIVERY");
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.ActiveForm;
            oForm.Freeze(true);
            oForm.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE;
            ((SAPbouiCOM.IEditText)oForm.Items.Item("ETDOCNUM").Specific).Value = docNum;
            oForm.Items.Item("1").Click();
            oForm.Freeze(false);
        }

        private void Add_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
         //  Global.G_UI_Application.ActivateMenuItem("1304");

        }

        public override void OnInitializeFormEvents()
        {
        }

        private void OnCustomInitialize()
        {

        }
    }
}
