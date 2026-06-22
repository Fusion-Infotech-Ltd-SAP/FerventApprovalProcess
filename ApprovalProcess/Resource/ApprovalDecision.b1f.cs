using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace ApprovalProcess.Resource
{
    [FormAttribute("ApprovalProcess.Resource.ApprovalDecision", "Resource/ApprovalDecision.b1f")]
    class ApprovalDecision : UserFormBase
    {
        public ApprovalDecision()
        {
        }

        private SAPbouiCOM.CheckBox CBNDCTN, CBDCMNTAPV, CBDCNAPV;
        private SAPbouiCOM.StaticText STDECISION, STTEXT1, STTEXT2, STTEXT3, STTEXT6, STTEXT7, STTEXT8, STTEXT9, STTEXT5, STTEXT4;
        private SAPbouiCOM.EditText ETOFROM, ETAFROM, ETATO, ETTFROM, ETTTO, ETRFROM, ETRTO, ETOTO;
        private SAPbouiCOM.Grid GRID01;
        private SAPbouiCOM.Button BtnOk, Cancel;
     
        public override void OnInitializeComponent()
        {
            this.CBNDCTN = ((SAPbouiCOM.CheckBox)(this.GetItem("CBNDCTN").Specific));
            this.CBDCMNTAPV = ((SAPbouiCOM.CheckBox)(this.GetItem("CBDCMNTAPV").Specific));
            this.CBDCNAPV = ((SAPbouiCOM.CheckBox)(this.GetItem("CBDCNAPV").Specific));
            this.STDECISION = ((SAPbouiCOM.StaticText)(this.GetItem("STDECISION").Specific));
            this.STTEXT1 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT1").Specific));
            this.STTEXT2 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT2").Specific));
            this.STTEXT3 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT3").Specific));
            this.ETOFROM = ((SAPbouiCOM.EditText)(this.GetItem("ETOFROM").Specific));
            this.ETOFROM.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETOFROM_ChooseFromListAfter);
            this.STTEXT6 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT6").Specific));
            this.ETAFROM = ((SAPbouiCOM.EditText)(this.GetItem("ETAFROM").Specific));
            this.ETAFROM.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETAFROM_ChooseFromListAfter);
            this.ETATO = ((SAPbouiCOM.EditText)(this.GetItem("ETATO").Specific));
            this.ETATO.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETATO_ChooseFromListAfter);
            this.STTEXT7 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT7").Specific));
            this.ETTFROM = ((SAPbouiCOM.EditText)(this.GetItem("ETTFROM").Specific));
            this.ETTFROM.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETTFROM_ChooseFromListAfter);
            this.ETTTO = ((SAPbouiCOM.EditText)(this.GetItem("ETTTO").Specific));
            this.ETTTO.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETTTO_ChooseFromListAfter);
            this.STTEXT8 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT8").Specific));
            this.ETRFROM = ((SAPbouiCOM.EditText)(this.GetItem("ETRFROM").Specific));
            this.ETRTO = ((SAPbouiCOM.EditText)(this.GetItem("ETRTO").Specific));
            this.STTEXT9 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT9").Specific));
            this.ETOTO = ((SAPbouiCOM.EditText)(this.GetItem("ETOTO").Specific));
            this.ETOTO.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETOTO_ChooseFromListAfter);
            this.STTEXT5 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT5").Specific));
            this.GRID01 = ((SAPbouiCOM.Grid)(this.GetItem("GRID01").Specific));
            this.BtnOk = ((SAPbouiCOM.Button)(this.GetItem("BtnOk").Specific));
            this.BtnOk.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.BtnOk_PressedAfter);
            this.BtnOk.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.BtnOk_PressedBefore);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.STTEXT4 = ((SAPbouiCOM.StaticText)(this.GetItem("STTEXT4").Specific));
            this.OnCustomInitialize();

        }

        //Orginator From
        private void ETOFROM_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLDCR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETOFROM").Specific).Value = dtbCFL.GetValue("USER_CODE", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }
        }

        //Orginator From
        private void ETOTO_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLDCR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETOTO").Specific).Value = dtbCFL.GetValue("USER_CODE", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }
        }

        //Authorizer
        private void ETAFROM_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLDCR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETAFROM").Specific).Value = dtbCFL.GetValue("USER_CODE", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }

        }

        //Authorizer
        private void ETATO_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLDCR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETATO").Specific).Value = dtbCFL.GetValue("USER_CODE", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }


        }

        //Templete
        private void ETTFROM_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID); // use UID from event
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

                if (cflEvent.SelectedObjects != null && !cflEvent.SelectedObjects.IsEmpty)
                {
                    SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETTFROM").Specific).Value = dtbCFL.GetValue("Name", 0).ToString();
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText("CFL Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }


        }


        //Templete
        private void ETTTO_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID); // use UID from event
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

                if (cflEvent.SelectedObjects != null && !cflEvent.SelectedObjects.IsEmpty)
                {
                    SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETTTO").Specific).Value = dtbCFL.GetValue("Name", 0).ToString();
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText("CFL Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }

        }


        private void BtnOk_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(pVal.FormUID);

            string CBNDCTN = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBNDCTN").Specific).Checked ? "Y" : "N";
            string CBDCMNTAPV = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBDCMNTAPV").Specific).Checked ? "Y" : "N";
            string CBDCNAPV = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBDCNAPV").Specific).Checked ? "Y" : "N";


            if (CBNDCTN == "N" && CBDCMNTAPV == "N" && CBDCNAPV == "N")
            {
                Global.GFunc.ShowError("Select At least one Decision");
                BubbleEvent = false;
            }

        }


        private void BtnOk_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item(pVal.FormUID);

            string CBNDCTN = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBNDCTN").Specific).Checked ? "Y" : "N";
            string CBDCMNTAPV = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBDCMNTAPV").Specific).Checked ? "Y" : "N";
            string CBDCNAPV = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBDCNAPV").Specific).Checked ? "Y" : "N";
            string ETOFROM = ((SAPbouiCOM.EditText)oform.Items.Item("ETOFROM").Specific).Value;
            string ETOTO = ((SAPbouiCOM.EditText)oform.Items.Item("ETOTO").Specific).Value;
            string ETAFROM = ((SAPbouiCOM.EditText)oform.Items.Item("ETAFROM").Specific).Value;
            string ETATO = ((SAPbouiCOM.EditText)oform.Items.Item("ETATO").Specific).Value;
            string ETTFROM = ((SAPbouiCOM.EditText)oform.Items.Item("ETTFROM").Specific).Value;
            string ETTTO = ((SAPbouiCOM.EditText)oform.Items.Item("ETTTO").Specific).Value;
            string ETRFROM = ((SAPbouiCOM.EditText)oform.Items.Item("ETRFROM").Specific).Value;
            string ETRTO = ((SAPbouiCOM.EditText)oform.Items.Item("ETRTO").Specific).Value;


            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oform.Items.Item("GRID01").Specific;
            SAPbouiCOM.DataTable dt = oGrid.DataTable;

            List<string> selectedTables = new List<string>();

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                string selected = dt.GetValue("Selected", i)?.ToString() ?? "N";
                if (selected == "Y")
                {
                    string tableName = dt.GetValue("Descr", i)?.ToString();
                    if (!string.IsNullOrEmpty(tableName))
                        selectedTables.Add($"'{tableName}'");
                }
            }

            //string tableFilter = selectedTables.Count > 0 ? $"T3.\"Descr\" IN ({string.Join(",", selectedTables)})" : "T3.\"Descr\" = ''";
            string tableFilter = selectedTables.Count > 0 ? $"''{string.Join("','", selectedTables)}''" : "''";
            //string tableFilter = selectedTables.Count > 0 ? $"({string.Join(",", selectedTables)})" : "T3.\"Descr\" = ''";


            Form_No_Status StatusList = new Form_No_Status();
            StatusList.Show();
            Form_No_Status.LoadData(CBNDCTN, CBDCMNTAPV, CBDCNAPV, ETOFROM, ETOTO, ETAFROM, ETATO, ETTFROM, ETTTO, ETRFROM, ETRTO,tableFilter);

        }


        public override void OnInitializeFormEvents()
        {
        }

        private void OnCustomInitialize()
        {

        }

    }
}
