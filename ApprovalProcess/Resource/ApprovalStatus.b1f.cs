using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;

namespace ApprovalProcess.Resource
{
    [FormAttribute("ApprovalProcess.Resource.ApprovalStatus", "Resource/ApprovalStatus.b1f")]
    class ApprovalStatus : UserFormBase
    {
        public ApprovalStatus()
        {
        }

        private SAPbouiCOM.CheckBox CBPNDING, CBAPPRVD, CBRJECT, CBCNCL;
        private SAPbouiCOM.StaticText STORGNTR, STATORZR, STTMPLT, STDATE, STTO, STDOCMNTS;
        private SAPbouiCOM.EditText ETORGNTRT, ETATORZRF, ETATORZRT, ETTMPLTF, ETTMPLTT, ETFROMDATE, ETTODATES, ETORGNTRF;
        private SAPbouiCOM.Grid GRID01;
        private SAPbouiCOM.Button BTOK, Cancel;


        public override void OnInitializeComponent()
        {
            this.CBPNDING = ((SAPbouiCOM.CheckBox)(this.GetItem("CBPNDING").Specific));
            this.CBAPPRVD = ((SAPbouiCOM.CheckBox)(this.GetItem("CBAPPRVD").Specific));
            this.CBRJECT = ((SAPbouiCOM.CheckBox)(this.GetItem("CBRJECT").Specific));
            this.CBCNCL = ((SAPbouiCOM.CheckBox)(this.GetItem("CBCNCL").Specific));
            this.STORGNTR = ((SAPbouiCOM.StaticText)(this.GetItem("STORGNTR").Specific));
            this.STATORZR = ((SAPbouiCOM.StaticText)(this.GetItem("STATORZR").Specific));
            this.STTMPLT = ((SAPbouiCOM.StaticText)(this.GetItem("STTMPLT").Specific));
            this.STDATE = ((SAPbouiCOM.StaticText)(this.GetItem("STDATE").Specific));
            this.STTO = ((SAPbouiCOM.StaticText)(this.GetItem("STTO").Specific));
            this.ETORGNTRF = ((SAPbouiCOM.EditText)(this.GetItem("ETORGNTRF").Specific));
            this.ETORGNTRF.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETORGNTRF_ChooseFromListAfter);
            this.ETORGNTRT = ((SAPbouiCOM.EditText)(this.GetItem("ETORGNTRT").Specific));
            this.ETORGNTRT.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETORGNTRT_ChooseFromListAfter);
            this.ETATORZRF = ((SAPbouiCOM.EditText)(this.GetItem("ETATORZRF").Specific));
            this.ETATORZRT = ((SAPbouiCOM.EditText)(this.GetItem("ETATORZRT").Specific));
            this.ETTMPLTF = ((SAPbouiCOM.EditText)(this.GetItem("ETTMPLTF").Specific));
            this.ETTMPLTF.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETTMPLTF_ChooseFromListAfter);
            this.ETTMPLTT = ((SAPbouiCOM.EditText)(this.GetItem("ETTMPLTT").Specific));
            this.ETTMPLTT.ChooseFromListAfter += new SAPbouiCOM._IEditTextEvents_ChooseFromListAfterEventHandler(this.ETTMPLTT_ChooseFromListAfter);
            this.ETFROMDATE = ((SAPbouiCOM.EditText)(this.GetItem("ETFROMDATE").Specific));
            this.ETTODATES = ((SAPbouiCOM.EditText)(this.GetItem("ETTODATES").Specific));
            this.STDOCMNTS = ((SAPbouiCOM.StaticText)(this.GetItem("STDOCMNTS").Specific));
            this.GRID01 = ((SAPbouiCOM.Grid)(this.GetItem("GRID01").Specific));
            this.BTOK = ((SAPbouiCOM.Button)(this.GetItem("BTOK").Specific));
            this.BTOK.PressedAfter += new SAPbouiCOM._IButtonEvents_PressedAfterEventHandler(this.BTOK_PressedAfter);
            this.BTOK.PressedBefore += new SAPbouiCOM._IButtonEvents_PressedBeforeEventHandler(this.BTOK_PressedBefore);
            this.Cancel = ((SAPbouiCOM.Button)(this.GetItem("2").Specific));
            this.OnCustomInitialize();

        }

        private void ETORGNTRF_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLSR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETORGNTRF").Specific).Value = dtbCFL.GetValue("USER_CODE", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }

        }

        private void ETORGNTRT_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLSR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETORGNTRT").Specific).Value = dtbCFL.GetValue("USER_CODE", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }

        }

        private void ETTMPLTF_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item(pVal.FormUID); // use UID from event
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal;

                if (cflEvent.SelectedObjects != null && !cflEvent.SelectedObjects.IsEmpty)
                {
                    SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETTMPLTF").Specific).Value = dtbCFL.GetValue("Name", 0).ToString();
                }
            }
            catch (Exception ex)
            {
                Application.SBO_Application.StatusBar.SetText("CFL Error: " + ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
           }
        }


        private void ETTMPLTT_ChooseFromListAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            try
            {
                SAPbouiCOM.Form oform = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLSR"); // DEFINE A FORM
                SAPbouiCOM.ISBOChooseFromListEventArg cflEvent = (SAPbouiCOM.ISBOChooseFromListEventArg)pVal; //Assign a cfl and call event
                string Uid = cflEvent.ChooseFromListUID;  // cfl unique id

                SAPbouiCOM.DataTable dtbCFL = cflEvent.SelectedObjects;
                if (!dtbCFL.IsEmpty)
                {
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETTMPLTT").Specific).Value = dtbCFL.GetValue("Name", 0).ToString();
                }
            }
            catch (Exception ex)
            {

            }

        }

       

        private void BTOK_PressedBefore(object sboObject, SAPbouiCOM.SBOItemEventArg pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLSR");

            string cbPending = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBPNDING").Specific).Checked ? "Y" : "N";
            string cbAprvd = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBAPPRVD").Specific).Checked ? "Y" : "N";
            string cbReject = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBRJECT").Specific).Checked ? "Y" : "N";
            string cbCncl = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBCNCL").Specific).Checked ? "Y" : "N";

            if(cbPending == "N" && cbAprvd == "N" && cbReject == "N" && cbCncl == "N")
            {
                Global.GFunc.ShowError("Select At least one Document Status");
                BubbleEvent = false;
            }
         
        }

        private void BTOK_PressedAfter(object sboObject, SAPbouiCOM.SBOItemEventArg pVal)
        {
            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLSR");

            string cbPending = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBPNDING").Specific).Checked ? "Y" : "N";
            string cbAprvd = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBAPPRVD").Specific).Checked ? "Y" : "N";
            string cbReject = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBRJECT").Specific).Checked ? "Y" : "N";
            string cbCncl = ((SAPbouiCOM.CheckBox)oform.Items.Item("CBCNCL").Specific).Checked ? "Y" : "N";
            string ETORGNTRF = ((SAPbouiCOM.EditText)oform.Items.Item("ETORGNTRF").Specific).Value;
            string ETORGNTRT = ((SAPbouiCOM.EditText)oform.Items.Item("ETORGNTRT").Specific).Value;
            string ETATORZRF = ((SAPbouiCOM.EditText)oform.Items.Item("ETATORZRF").Specific).Value;
            string ETATORZRT = ((SAPbouiCOM.EditText)oform.Items.Item("ETATORZRT").Specific).Value;
            string ETTMPLTF = ((SAPbouiCOM.EditText)oform.Items.Item("ETTMPLTF").Specific).Value;
            string ETTMPLTT = ((SAPbouiCOM.EditText)oform.Items.Item("ETTMPLTT").Specific).Value;
            string ETFROMDATE = ((SAPbouiCOM.EditText)oform.Items.Item("ETFROMDATE").Specific).Value;
            string ETTODATES = ((SAPbouiCOM.EditText)oform.Items.Item("ETTODATES").Specific).Value;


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


            From_No_Decision decisonList = new From_No_Decision();
            decisonList.Show();
            From_No_Decision.LoadData(cbPending, cbAprvd, cbReject, cbCncl, ETORGNTRF, ETORGNTRT, ETATORZRF, ETATORZRT, ETTMPLTF, ETTMPLTT, ETFROMDATE, ETTODATES, tableFilter);

        }


        public override void OnInitializeFormEvents()
        {
           

        }

        private void OnCustomInitialize()
        {

        }

        private void Form_LoadAfter(SAPbouiCOM.SBOItemEventArg pVal)
        {
           

        }

    }
}
