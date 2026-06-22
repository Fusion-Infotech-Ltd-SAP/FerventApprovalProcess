using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace ApprovalProcess.Resource
{
    [FormAttribute("ApprovalProcess.Resource.From_No_Decision", "Resource/From_No_Decision.b1f")]
    class From_No_Decision : UserFormBase
    {
        private SAPbouiCOM.Matrix MTX01;
        private SAPbouiCOM.Button Add,Cancel;

        public From_No_Decision()
        {
        }

        public override void OnInitializeComponent()
        {
            this.MTX01 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX01").Specific));
            this.Add = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Add.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Add_PressedBefore);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }

        internal static void LoadData(string cbPending, string cbAprvd, string cbReject, string cbCncl, string ETORGNTRF, string ETORGNTRT, string ETATORZRF, string ETATORZRT, string ETTMPLTF, string ETTMPLTT, string ETFROMDATE, string ETTODATES, string tableFilter)
        {
            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLD");
            oform.Freeze(true);
            SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_DH_APPDECSN");
            SAPbouiCOM.DBDataSource DBDataSourceLine1 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_DH_OLCM");
            SAPbouiCOM.DBDataSource DBDataSourceLine2 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("OUSR");
            SAPbouiCOM.DBDataSource DBDataSourceLine3 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT");
            SAPbouiCOM.DBDataSource DBDataSourceLine4 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("OWST");
            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
            SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
           

            rSet.DoQuery($"CALL GET_APPROVALS_LIST ('{cbPending}','{cbAprvd}','{cbReject}','{cbCncl}','{ETORGNTRF}','{ETORGNTRT}','{ETATORZRF}','{ETATORZRT}','{ETTMPLTF}','{ETTMPLTT}','{ETFROMDATE}','{ETTODATES}',{tableFilter})");

            List<string> statusList = new List<string>();
            for (int irow = 0; irow < rSet.RecordCount; irow++)
            {
                if (irow >= DBDataSourceLine.Size) DBDataSourceLine.InsertRecord(irow);
                if (irow >= DBDataSourceLine4.Size) DBDataSourceLine4.InsertRecord(irow);
                if (irow >= DBDataSourceLine1.Size) DBDataSourceLine1.InsertRecord(irow);
                if (irow >= DBDataSourceLine2.Size) DBDataSourceLine2.InsertRecord(irow);
                if (irow >= DBDataSourceLine3.Size) DBDataSourceLine3.InsertRecord(irow);

                DBDataSourceLine.SetValue("DocEntry", irow, rSet.Fields.Item("DocEntry").Value.ToString() ?? "");
                DBDataSourceLine4.SetValue("WstCode", irow, rSet.Fields.Item("WstCode").Value.ToString() ?? "");
                DBDataSourceLine1.SetValue("U_Desc", irow, rSet.Fields.Item("DocumentType").Value.ToString() ?? "");
                DBDataSourceLine1.SetValue("DocNum", irow, rSet.Fields.Item("DocumentNo").Value.ToString() ?? "");
                DBDataSourceLine1.SetValue("Object", irow, rSet.Fields.Item("DocumentDate").Value.ToString() ?? "");
                DBDataSourceLine2.SetValue("USER_CODE", irow, rSet.Fields.Item("Orginator").Value.ToString() ?? "");
                DBDataSourceLine2.SetValue("U_Name", irow, rSet.Fields.Item("Authorizer").Value.ToString() ?? "");
                DBDataSourceLine3.SetValue("Object", irow, rSet.Fields.Item("Templete").Value.ToString() ?? "");
                DBDataSourceLine4.SetValue("Name", irow, rSet.Fields.Item("Stage").Value.ToString() ?? "");
                DBDataSourceLine1.SetValue("U_Amt", irow, rSet.Fields.Item("Amount").Value.ToString() ?? "");
                DBDataSourceLine1.SetValue("U_CardName", irow, rSet.Fields.Item("Customers").Value.ToString() ?? "");
                DBDataSourceLine.SetValue("U_STATUS", irow, rSet.Fields.Item("Status").Value.ToString() ?? "");
                statusList.Add(rSet.Fields.Item("Status").Value?.ToString() ?? "");
                //to move recordset
                rSet.MoveNext();
            }
            MTX01.LoadFromDataSource();

            SAPbouiCOM.CommonSetting common = MTX01.CommonSetting;


            for (int i = 1; i <= MTX01.RowCount; i++)
            {
                string status = statusList[i - 1];
                if (status == "A" || status == "R")
                {
                    common.SetCellEditable(i, MTX01.Columns.Count - 3, false);
                    common.SetCellEditable(i, MTX01.Columns.Count - 1, false);
                }
                else
                {
                    common.SetCellEditable(i, MTX01.Columns.Count - 3, true);
                    common.SetCellEditable(i, MTX01.Columns.Count - 1, true);
                }
            }


            MTX01.AutoResizeColumns();
            oform.Freeze(false);
        }


        private void Add_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbobsCOM.Recordset rSet1 = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbobsCOM.Recordset rMin = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbobsCOM.Recordset rQuery = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLD");
            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;

            SAPbouiCOM.EditText CLDOCENTRY = (SAPbouiCOM.EditText)MTX01.GetCellSpecific("CLDOCENTRY", 1);
            string docEntry = CLDOCENTRY.Value;

            SAPbouiCOM.EditText CLWSTCODE = (SAPbouiCOM.EditText)MTX01.GetCellSpecific("CLWSTCODE", 1);
            string WstCode = CLWSTCODE.Value;


            string qsTr = $"SELECT \"DocEntry\",\"VisOrder\",\"U_STAGEID\",\"U_STATUS\" " +
                          $"FROM \"@FIL_DR_APPDECSN\" " +
                          $"WHERE \"DocEntry\" = {docEntry} AND \"U_STAGEID\" = '{WstCode}'";

            rSet1.DoQuery(qsTr);

            if (rSet1.RecordCount == 1)
            {
                rSet1.MoveFirst();
                int currentVisOrder = Convert.ToInt32(rSet1.Fields.Item("VisOrder").Value);

                string updateStage = $"UPDATE \"@FIL_DR_APPDECSN\" SET \"U_STATUS\" = 'A', \"U_DESCNDT\" = '{DateTime.Now:yyyy-MM-dd}' " +
                                     $"WHERE \"DocEntry\" = {docEntry} AND \"U_STAGEID\" = '{WstCode}'";
                rSet1.DoQuery(updateStage);

                string updateSubStage = $"UPDATE \"@FIL_DR_APPDECSS\" SET \"U_STATUS\" = 'A' " +
                                        $"WHERE \"DocEntry\" = {docEntry} AND \"U_STAGEID\" = '{WstCode}'";
                rSet1.DoQuery(updateSubStage);

                string qMin = $"SELECT MIN(\"VisOrder\") AS \"MinOrder\" " +
                              $"FROM \"@FIL_DR_APPDECSN\" " +
                              $"WHERE \"DocEntry\" = {docEntry} AND \"U_STATUS\" = 'P'";
                rMin.DoQuery(qMin);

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
                                  $"SUM(CASE WHEN \"U_STATUS\" = 'A' THEN 1 ELSE 0 END) AS ApprovedCount " +
                                  $"FROM \"@FIL_DR_APPDECSN\" " +
                                  $"WHERE \"DocEntry\" = {docEntry}";
                rSet1.DoQuery(countQry);

                int totalCount = Convert.ToInt32(rSet1.Fields.Item("TotalCount").Value);
                int approvedCount = Convert.ToInt32(rSet1.Fields.Item("ApprovedCount").Value);

                if (totalCount > 0 && totalCount == approvedCount)
                {

                    string tableName = "SELECT T1.\"TableName\" FROM \"@FIL_DH_APPDECSN\" T0 " +
                                     "INNER JOIN \"OUTB\" T1 ON T1.\"UsedInObj\" = T0.\"U_OBJTYPE\" " +
                                     "WHERE T0.\"DocEntry\" = " + docEntry + " AND T1.\"TblNum\" IN (25,136)";

                    rSet1.DoQuery(tableName);
                    string targetTable = "@" + rSet1.Fields.Item(0).Value.ToString();

                    string aprvdLc = "UPDATE T1 SET T1.\"U_APRVSTTS\" = 'A' " +
                                     "FROM \"@FIL_DH_APPDECSN\" T0 " +
                                     "INNER JOIN \"" + targetTable + "\" T1 ON T1.\"DocEntry\" = T0.\"U_DOCENTRY\" " +
                                     "WHERE T0.\"DocEntry\" = " + docEntry;

                    rSet1.DoQuery(aprvdLc);
                }
            }

        }

   
        public override void OnInitializeFormEvents()
        {
        }

       

        private void OnCustomInitialize()
        {

        }

       
    }
}
