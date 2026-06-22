using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using SAPbouiCOM.Framework;

namespace ApprovalProcess.Resource
{
    class FIL_FRM_SYS_952
    {
        public FIL_FRM_SYS_952()
        {
            Application.SBO_Application.ItemEvent += new SAPbouiCOM._IApplicationEvents_ItemEventEventHandler(SBO_Application_ItemEvent);
        }


        private void SBO_Application_ItemEvent(string FormUID, ref SAPbouiCOM.ItemEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;
           
            try
            {
                //SAPbouiCOM.Form G_Form = Global.G_UI_Application.Forms.Item(pVal.FormUID);
                //Query FormTypeEx 143
                if (pVal.FormTypeEx == "952" && pVal.EventType == SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED && pVal.BeforeAction == false)
                {
                    if (GlobalVariables.SelectedRowInMTX04 > 0)
                    {
                        SAPbouiCOM.Form queryForm = Application.SBO_Application.Forms.Item(pVal.FormUID);
                        SAPbouiCOM.Matrix queryMatrix = (SAPbouiCOM.Matrix)queryForm.Items.Item("6").Specific;

                        string selectedQueryName = ((SAPbouiCOM.EditText)queryMatrix.Columns.Item("1").Cells.Item(pVal.Row).Specific).Value;

                        SAPbouiCOM.Form mainForm = Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
                        SAPbouiCOM.Matrix mainMatrix = (SAPbouiCOM.Matrix)mainForm.Items.Item("MTX04").Specific;

                        SAPbobsCOM.Recordset rSet = (SAPbobsCOM.Recordset)Global.oComp.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset);
                        string qStr = $"SELECT \"IntrnalKey\" FROM \"OUQR\" WHERE \"QName\" = '{selectedQueryName}'";
                        rSet.DoQuery(qStr);
                        if (rSet.RecordCount > 0)
                        {
                            mainMatrix.SetCellWithoutValidation(GlobalVariables.SelectedRowInMTX04, "CLQUERYID", rSet.Fields.Item("IntrnalKey").Value.ToString());
                        }
                         ((SAPbouiCOM.EditText)mainMatrix.Columns.Item("CLVISORDER").Cells.Item(GlobalVariables.SelectedRowInMTX04).Specific).Value = GlobalVariables.SelectedRowInMTX04.ToString();
                        ((SAPbouiCOM.EditText)mainMatrix.Columns.Item("ETQRYNAME").Cells.Item(GlobalVariables.SelectedRowInMTX04).Specific).Value = selectedQueryName;
                    
                     //   Application.SBO_Application.StatusBar.SetText("Query name selected: " + selectedQueryName, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
                       
                        GlobalVariables.SelectedRowInMTX04 = -1;
                        AddRow_Item3(mainForm);
                        queryForm.Close();
                    }
                }
            }


            catch (Exception ex)
            {
                Application.SBO_Application.SetStatusBarMessage("Error in Itemevnt for SAP Screen - " + ex.ToString(), SAPbouiCOM.BoMessageTime.bmt_Medium, true);
            }
        }

        private static void AddRow_Item3(SAPbouiCOM.Form pForm)
        {
            //oForm.Freeze(true);
            pForm.Freeze(true);
            SAPbouiCOM.DBDataSource oDataSource = pForm.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLQ");
            SAPbouiCOM.Matrix oMatrix = (SAPbouiCOM.Matrix)pForm.Items.Item("MTX04").Specific;
            oMatrix.FlushToDataSource();
            oDataSource.InsertRecord(oDataSource.Size);
            if (oDataSource.Size > 1)
                for (int i = oDataSource.Size - 2; i >= 0; i--)
                {
                    if (oDataSource.GetValue("U_QUERYID", i) == "")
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
    }

   
}
