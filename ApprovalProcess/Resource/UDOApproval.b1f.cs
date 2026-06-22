using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace ApprovalProcess.Resource
{
    [FormAttribute("ApprovalProcess.Resource.UDOApproval", "Resource/UDOApproval.b1f")]
    class UDOApproval : UserFormBase
    {
        public UDOApproval()
        {
         // Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        }


        private SAPbouiCOM.StaticText STDESC, STNAME, STTEXT, STTEXT1;
        private SAPbouiCOM.EditText ETNAME, ETDESC, ETDOCENTRY;
        private SAPbouiCOM.CheckBox CBACTIVE;
        private SAPbouiCOM.Button Add, Cancel;
        private SAPbouiCOM.Folder TAB01,TAB02,TAB03,TAB04;

        private SAPbouiCOM.Matrix MTX01, MTX03, MTX04;

        private SAPbouiCOM.OptionBtn RBCONDS, RBCONDS1;

     

        public override void OnInitializeComponent()
        {
            this.STDESC = ((SAPbouiCOM.StaticText)(this.GetItem("STDESC").Specific));
            this.STNAME = ((SAPbouiCOM.StaticText)(this.GetItem("STNAME").Specific));
            this.STTEXT = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT").Specific));
            this.ETNAME = ((SAPbouiCOM.EditText)(this.GetItem("ETNAME").Specific));
            this.ETDESC = ((SAPbouiCOM.EditText)(this.GetItem("ETDESC").Specific));
            this.CBACTIVE = ((SAPbouiCOM.CheckBox)(this.GetItem("CBACTIVE").Specific));
            this.Add = ((SAPbouiCOM.Button)(this.GetItem("1").Specific));
            this.Add.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.Add_PressedBefore);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.TAB01 = ((SAPbouiCOM.Folder)(this.GetItem("TAB01").Specific));
            this.TAB02 = ((SAPbouiCOM.Folder)(this.GetItem("TAB02").Specific));
            this.TAB03 = ((SAPbouiCOM.Folder)(this.GetItem("TAB03").Specific));
            this.TAB04 = ((SAPbouiCOM.Folder)(this.GetItem("TAB04").Specific));
            this.MTX01 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX01").Specific));
            this.MTX01.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.MTX01_ChooseFromListAfter);
            this.MTX03 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX03").Specific));
            this.MTX03.ChooseFromListAfter += new SAPbouiCOM._IMatrixEvents_ChooseFromListAfterEventHandler(this.MTX03_ChooseFromListAfter);
            this.MTX04 = ((SAPbouiCOM.Matrix)(this.GetItem("MTX04").Specific));
            this.MTX04.DoubleClickAfter += new SAPbouiCOM._IMatrixEvents_DoubleClickAfterEventHandler(this.MTX04_DoubleClickAfter);
            this.RBCONDS = ((SAPbouiCOM.OptionBtn)(this.GetItem("RBCONDS").Specific));
           // this.RBCONDS.ClickAfter += new SAPbouiCOM._IOptionBtnEvents_ClickAfterEventHandler(this.RBCONDS_ClickAfter);
            this.RBCONDS1 = ((SAPbouiCOM.OptionBtn)(this.GetItem("RBCONDS1").Specific));
           // this.RBCONDS1.ClickAfter += new SAPbouiCOM._IOptionBtnEvents_ClickAfterEventHandler(this.RBCONDS1_ClickAfter);
            this.STTEXT1 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT1").Specific));
            this.ETDOCENTRY = ((SAPbouiCOM.EditText)(this.GetItem("ETDOCENTRY").Specific));
            this.LinkedButton0 = ((SAPbouiCOM.LinkedButton)(this.GetItem("Item_0").Specific));
            this.Grid0 = ((SAPbouiCOM.Grid)(this.GetItem("GRID01").Specific));

            this.OnCustomInitialize();

        }

        private void Add_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID);
            if (oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE || oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                ClearBlankRow(ref oform);
                ClearBlankRowMtx03(ref oform);
                ClearBlankRowMtx04(ref oform);

                if(oform.Mode == SAPbouiCOM.BoFormMode.fm_ADD_MODE)
                {
                    string qstr = "Select IfNull(Max(TO_INTEGER(\"Code\")) + 1, 1) As \"Code\" From \"@FIL_MH_APPTMPLT\"";
                    SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                    rSet.DoQuery(qstr);
                    oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT").SetValue("Code", 0, rSet.Fields.Item("Code").Value.ToString());
                }
              

                SAPbouiCOM.OptionBtn Always = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS").Specific;
                SAPbouiCOM.OptionBtn Query = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS1").Specific;

                if (Always.Selected)
                {
                    oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT").SetValue("U_CONDS", 0,"A");
                }
                else if (Query.Selected)
                {
                    oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT").SetValue("U_CONDS", 0, "Q");
                }

                addGridItem(ref oform);
            }

        }

        private void MTX01_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
            SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLO");
            SAPbobsCOM.Recordset ors = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
            string Uid = cflEvent.ChooseFromListUID;  // cfl unique id
            string UserID = "";

            SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
            if (!dtbCFL.IsEmpty)
            {
                UserID = dtbCFL.GetValue("USERID", 0).ToString();

                string strqry = $"select top 1 \"U_NAME\" AS \"UserName\",\"USERID\" As \"UserId\",IFNULL(T1.\"Name\",'') AS \"Department\",T0.\"USER_CODE\" AS \"Code\" from \"OUSR\" T0 " +
                                $"LEFT OUTER JOIN \"OUDP\" T1 ON T1.\"Code\" = T0.\"Department\" "+
                                $"WHERE \"USERID\" ='"+UserID+"'";

                ors.DoQuery(strqry);
                oform.Freeze(true);

                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLVISORDER").Cells.Item(pVal.Row).Specific).Value = pVal.Row.ToString();
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLUSERID").Cells.Item(pVal.Row).Specific).Value = ors.Fields.Item("UserId").Value.ToString();
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLUSER").Cells.Item(pVal.Row).Specific).Value = ors.Fields.Item("UserName").Value.ToString();
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLDPRTMNT").Cells.Item(pVal.Row).Specific).Value =  ors.Fields.Item("Department").Value.ToString();
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("USERCODE").Cells.Item(pVal.Row).Specific).Value =  ors.Fields.Item("Code").Value.ToString();

                oform.Freeze(false);
                AddRow_Item(oform);
            }
        }




        private void MTX03_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {

            SAPbobsCOM.Recordset StageRset = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            SAPbouiCOM.Matrix MTX03 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX03").Specific;
            SAPbouiCOM.DBDataSource DBDataSourceLineT3 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLS");

            SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
            string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

            SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;

            oform.Freeze(true);
            if (!dtbCFL.IsEmpty)
            {
               string  WstCode = dtbCFL.GetValue("WstCode", 0).ToString();

                string StargeQuery = $"SELECT \"WstCode\",\"Name\",\"Remarks\" FROM \"OWST\" WHERE \"WstCode\" = {WstCode}";
                MTX03.FlushToDataSource();
                StageRset.DoQuery(StargeQuery);

                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLVISORDER").Cells.Item(pVal.Row).Specific).Value = pVal.Row.ToString();
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLCODE").Cells.Item(pVal.Row).Specific).Value = StageRset.Fields.Item("WstCode").Value.ToString();
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLWSTNAME").Cells.Item(pVal.Row).Specific).Value = StageRset.Fields.Item("Name").Value.ToString();
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLWSTRMRKS").Cells.Item(pVal.Row).Specific).Value = StageRset.Fields.Item("Remarks").Value.ToString();
           
                oform.Freeze(false);
                AddRow_Item2(oform);
            }
         
        }

        private void RBCONDS_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            oform.Freeze(true);
            SAPbouiCOM.OptionBtn RBCONDS = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS").Specific;
            SAPbouiCOM.OptionBtn RBCONDS1 = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS1").Specific;
            RBCONDS1.GroupWith("RBCONDS");

            SAPbouiCOM.Item mtxItem = oform.Items.Item("MTX04");
            mtxItem.Enabled = false;

            oform.Freeze(false);
        }

        private void RBCONDS1_ClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            oform.Freeze(true);
            SAPbouiCOM.OptionBtn RBCONDS = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS").Specific;
            SAPbouiCOM.OptionBtn RBCONDS1 = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS1").Specific;
            RBCONDS.GroupWith("RBCONDS1");
            SAPbouiCOM.Item mtxItem = oform.Items.Item("MTX04");
            mtxItem.Enabled = true;
            oform.Freeze(false);
        }

        private void Form_DataLoadAfter(ref SAPbouiCOM.BusinessObjectInfo pVal)
        {

            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");

            DataLoad(oform);
        }

        private void MTX04_DoubleClickAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            oform.Freeze(true);
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)oform.Items.Item("MTX04").Specific;
            oMatrix.Columns.Item("ETQRYNAME").Cells.Item(pVal.Row).Click(SAPbouiCOM.BoCellClickType.ct_Regular);
           
            Application.SBO_Application.ActivateMenuItem("4865");

            SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLQ");
            GlobalVariables.SelectedRowInMTX04 = pVal.Row;

           
            oform.Freeze(false);
        }

       
        private static void AddRow_Item(SAPbouiCOM.Form pForm)
        {
            //oForm.Freeze(true);
            pForm.Freeze(true);
            SAPbouiCOM.DBDataSource oDataSource = pForm.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLO");
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX01").Specific;
            oMatrix.FlushToDataSource();
            oDataSource.InsertRecord(oDataSource.Size);
            if (oDataSource.Size > 1)
                for (int i = oDataSource.Size - 2; i >= 0; i--)
                {
                    if (oDataSource.GetValue("U_USERID", i) == "")
                        oDataSource.RemoveRecord(i);
                    else
                        break;
                }
            for (int i = 0; i < oDataSource.Size; i++)
            {
                oDataSource.SetValue("LineId", i, (i + 1).ToString());
            }
            oMatrix.Clear();
            oMatrix.LoadFromDataSource();
            //oForm.Freeze(false);
            pForm.Freeze(false);
        }

        private static void AddRow_Item2(SAPbouiCOM.Form pForm)
        {
            //oForm.Freeze(true);
            pForm.Freeze(true);
            SAPbouiCOM.DBDataSource oDataSource = pForm.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLS");
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX03").Specific;
            oMatrix.FlushToDataSource();
            oDataSource.InsertRecord(oDataSource.Size);
            if (oDataSource.Size > 1)
                for (int i = oDataSource.Size - 2; i >= 0; i--)
                {
                    if (oDataSource.GetValue("U_WSTCODE", i) == "")
                        oDataSource.RemoveRecord(i);
                    else
                        break;
                }
            for (int i = 0; i < oDataSource.Size; i++)
            {
                oDataSource.SetValue("LineId", i, (i + 1).ToString());
            }
            oMatrix.Clear();
            oMatrix.LoadFromDataSource();
            //oForm.Freeze(false);
            pForm.Freeze(false);
        }

        private static void ClearBlankRow(ref SAPbouiCOM.Form pForm)
        {

            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX01").Specific;
            for (int i = oMatrix.RowCount; i >= 1; i--)
            {
                string cCombo = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("USERCODE").Cells.Item(i).Specific).Value;
                if (((SAPbouiCOM.EditText)oMatrix.Columns.Item("USERCODE").Cells.Item(i).Specific).Value == "")
                    oMatrix.DeleteRow(i);
                else
                    break;
            }

        }


        private static void ClearBlankRowMtx03(ref SAPbouiCOM.Form pForm)
        {

            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX03").Specific;
            for (int i = oMatrix.RowCount; i >= 1; i--)
            {
                string cCombo = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLCODE").Cells.Item(i).Specific).Value;
                if (((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLCODE").Cells.Item(i).Specific).Value == "")
                    oMatrix.DeleteRow(i);
                else
                    break;
            }

        }

        private static void ClearBlankRowMtx04(ref SAPbouiCOM.Form pForm)
        {

            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX04").Specific;
            for (int i = oMatrix.RowCount; i >= 1; i--)
            {
                string cCombo = ((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLQUERYID").Cells.Item(i).Specific).Value;
                if (((SAPbouiCOM.EditText)oMatrix.Columns.Item("CLQUERYID").Cells.Item(i).Specific).Value == "")
                    oMatrix.DeleteRow(i);
                else
                    break;
            }

        }


        private static void addGridItem(ref SAPbouiCOM.Form pForm)
        {
            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)pForm.Items.Item("GRID01").Specific;
            SAPbouiCOM.DBDataSource oDataSource = pForm.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLD");
            SAPbouiCOM.DataTable dt = oGrid.DataTable;

            oDataSource.Clear();

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                string selected = dt.GetValue("Selected", i).ToString();
                 if (selected != "Y") continue;

                oDataSource.InsertRecord(oDataSource.Size);
                oDataSource.Offset = oDataSource.Size - 1;

                oDataSource.SetValue("U_VISORDER", oDataSource.Offset, (i+1).ToString());
                oDataSource.SetValue("U_OBJTYPE", oDataSource.Offset, dt.GetValue("UsedInObj", i).ToString());
                i++;
            }
        }

        private static void DataLoad(SAPbouiCOM.Form oform)
        {
            //  SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            //TAB01
            string Code = oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT").GetValue("Code", 0);
            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
            //    SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLO");
            SAPbobsCOM.Recordset ors = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            oform.Freeze(true);

            string query = $@"
                                            SELECT 
                                                T0.""U_VISORDER"" As ""VisOder"",
                                                T1.""USER_CODE"" AS ""UserCode"",
                                                IFNULL(T2.""Name"", '') AS ""Department"",
                                                T0.""U_VISORDER"" AS ""VisOrder"",
                                                T1.""U_NAME"" AS ""UserName""
                                            FROM ""@FIL_MR_APPTMPLO"" T0
                                            INNER JOIN ""OUSR"" T1 ON T1.""USERID"" = T0.""U_USERID""
                                            LEFT OUTER JOIN ""OUDP"" T2 ON T2.""Code"" = T1.""Department""
                                            WHERE T0.""Code"" = '{Code}'
                                            ORDER BY CAST(T0.""LineId"" AS INT)";

            ors.DoQuery(query);

            int actualRowCount = ors.RecordCount;
            int currentIndex = 1;

            while (!ors.EoF)
            {
                MTX01.AddRow();
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLVISORDER").Cells.Item(currentIndex).Specific).Value = ors.Fields.Item("VisOder").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLUSER").Cells.Item(currentIndex).Specific).Value = ors.Fields.Item("UserName").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("CLDPRTMNT").Cells.Item(currentIndex).Specific).Value = ors.Fields.Item("Department").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX01.Columns.Item("USERCODE").Cells.Item(currentIndex).Specific).Value = ors.Fields.Item("UserCode").Value?.ToString() ?? "";
                currentIndex++;
                ors.MoveNext();
            }

            if (MTX01.RowCount > actualRowCount)
            {
                for (int i = MTX01.RowCount; i > actualRowCount; i--)
                {
                    MTX01.DeleteRow(i);
                }
            }

            AddRow_Item(oform);

            if (oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                oform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE;
            }

            oform.Freeze(false);



            //TAB02

            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oform.Items.Item("GRID01").Specific;
            SAPbouiCOM.DataTable dt = oGrid.DataTable;

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                string Object = oform.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT").GetValue("Object", 0);
                string Document = oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLD").GetValue("U_OBJTYPE", 0);

                try
                {
                    if (Document != null)
                    {
                        dt.SetValue("Selected", i, "Y");
                    }
                    else
                    {
                        dt.SetValue("Selected", i, "N");
                    }
                }
                catch (Exception ex)
                {

                }

            }


            //TAB03

            SAPbouiCOM.Matrix MTX03 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX03").Specific;
            SAPbouiCOM.DBDataSource DBDataSourceLineT3 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLS");
            SAPbobsCOM.Recordset Rset = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);

            string QsTr = $"SELECT \"U_VISORDER\" As \"VisOrder\",T2.\"Name\", T2.\"Remarks\",T2.\"WstCode\",T0.\"U_CONDS\" AS \"Conditon\" " +
                          "FROM \"@FIL_MH_APPTMPLT\" T0 " +
                          "INNER JOIN \"@FIL_MR_APPTMPLS\" T1 ON T1.\"Code\" = T0.\"Code\" " +
                          "INNER JOIN \"OWST\" T2 ON T2.\"WstCode\" = T1.\"U_WSTCODE\" " +
                          $"WHERE T0.\"Code\" = '{Code}'";


            Rset.DoQuery(QsTr);

            // Clear existing rows
            if (MTX03.RowCount > 0)
            {
                for (int i = MTX03.RowCount; i >= 1; i--)
                {
                    MTX03.DeleteRow(i);
                }
            }

            // Fill matrix with new data
            int rowIndex = 1;
            while (!Rset.EoF)
            {
                MTX03.AddRow();
                string value = Rset.Fields.Item("Name").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLVISORDER").Cells.Item(rowIndex).Specific).Value = Rset.Fields.Item("VisOrder").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLCODE").Cells.Item(rowIndex).Specific).Value = Rset.Fields.Item("WstCode").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLWSTNAME").Cells.Item(rowIndex).Specific).Value = Rset.Fields.Item("Name").Value?.ToString() ?? "";
                ((SAPbouiCOM.EditText)MTX03.Columns.Item("CLWSTRMRKS").Cells.Item(rowIndex).Specific).Value = Rset.Fields.Item("Remarks").Value?.ToString() ?? "";

                rowIndex++;
                Rset.MoveNext();
            }

            AddRow_Item2(oform);

            //Tab 04
            oform.Freeze(true);
            SAPbouiCOM.Form oForm = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
            SAPbouiCOM.DBDataSource ds = oForm.DataSources.DBDataSources.Item("@FIL_MH_APPTMPLT");
            SAPbobsCOM.Recordset Qset = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
            SAPbouiCOM.Matrix MTX04 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX04").Specific;
            SAPbouiCOM.DBDataSource DBDataSourceLineT4 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLQ");

            if (ds.Size == 0)
            {
                Application.SBO_Application.MessageBox("No data found.");
                return;
            }
            oform.Items.Item("TAB04").Click();
            string uConds = ds.GetValue("U_CONDS", 0).Trim();
            if (uConds == "A")
            {
                SAPbouiCOM.OptionBtn RBCONDS = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS").Specific;
                RBCONDS.Selected = true;
            }
            else if (uConds == "Q")
            {
                SAPbouiCOM.OptionBtn RBCONDS1 = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS1").Specific;
                RBCONDS1.Selected = true;
            }
            else
            {
                Application.SBO_Application.MessageBox("Invalid U_CONDS: " + uConds);
            }

            oform.Items.Item("TAB01").Click();
            if (oform.Mode == SAPbouiCOM.BoFormMode.fm_UPDATE_MODE)
            {
                oform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE;
            }


            string Query = $"SELECT T1.\"IntrnalKey\",T1.\"QName\" from \"@FIL_MR_APPTMPLQ\" T0 " +
                          $"INNER JOIN \"OUQR\" T1 ON T1.\"IntrnalKey\" = T0.\"U_QUERYID\"" +
                          $"WHERE T0.\"Code\" = '{Code}'";


            Qset.DoQuery(Query);

            if (MTX04.RowCount > 0)
            {
                for (int i = MTX04.RowCount; i >= 1; i--)
                {
                    MTX04.DeleteRow(i);
                }

                rowIndex = 1;
                while (!Qset.EoF)
                {
                    MTX04.AddRow();
                    ((SAPbouiCOM.EditText)MTX04.Columns.Item("ETQRYNAME").Cells.Item(rowIndex).Specific).Value = Qset.Fields.Item("QName").Value?.ToString() ?? "";
                    rowIndex++;
                    Qset.MoveNext();
                }

                oform.Freeze(false);

            }
        }





        public override void OnInitializeFormEvents()
        {
            this.DataLoadAfter += new DataLoadAfterHandler(this.Form_DataLoadAfter);

        }

        private void OnCustomInitialize()
        {

        }

   
        private SAPbouiCOM.LinkedButton LinkedButton0;
        private SAPbouiCOM.Grid Grid0;
        private SAPbouiCOM.EditText EditText0;
    }
}
