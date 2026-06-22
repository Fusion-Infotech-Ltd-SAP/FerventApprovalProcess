using ApprovalProcess.Resource;
using SAPbouiCOM.Framework;
using System;
using System.Collections.Generic;
using System.Text;

namespace ApprovalProcess
{
    class Menu
    {
        public void BasicStart()
        {
            CompanyConnection(); //1)Company connection 
            CreateMainMenu("43520", "FIL_MN_Approval", "Custom Approval Process", 15, 2, false);//parent 2 step
            //CreateMainMenu("FIL_MN_TARGET", "FIL_MASTER", "Master", 0, 2, false);
            //String Menu
            CreateMainMenu("FIL_MN_Approval", "FIL_Approval", "Approval Templete", 0, 1, false);
         //   CreateMainMenu("FIL_MN_Approval", "FIL_ApprovalSts", "Approval Templete Status Report", 1, 1, false);
            CreateMainMenu("FIL_MN_Approval", "FIL_ApprovalDC", "Approval Dicision Report", 2, 1, false);
            // ((SAPbouiCOM.MenuItem)Application.SBO_Application.Menus.Item("2050")).String = "Sales Order New";

        }

        public void SBO_Application_MenuEvent(ref SAPbouiCOM.MenuEvent pVal, out bool BubbleEvent)
        {
            BubbleEvent = true;

            try
            {
                if (pVal.BeforeAction && pVal.MenuUID == "FIL_Approval")
                {
                    string formUID = "FIL_FRM_MH_APPTMPLT"; // Unique ID for the form
                                                            // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form is already open.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }
                    UDOApproval activeForm = new UDOApproval();
                    activeForm.Show();
                    SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
                    oform.Items.Item("TAB01").Click();
                    SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
                    MTX01.AutoResizeColumns();
                    SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLO");
                    Global.GFunc.SetNewLineForEditText(MTX01, DBDataSourceLine, 1, "");

                    //2nd Tab
                    GridCheckBox(ref oform);

                    //3rd Tab

                    SAPbouiCOM.OptionBtn RBCONDS = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS").Specific;
                    SAPbouiCOM.OptionBtn RBCONDS1 = (SAPbouiCOM.OptionBtn)oform.Items.Item("RBCONDS1").Specific;
                    RBCONDS1.GroupWith("RBCONDS");
                    RBCONDS.GroupWith("RBCONDS1");

                    SAPbouiCOM.Matrix MTX03 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX03").Specific;
                    MTX03.AutoResizeColumns();
                    SAPbouiCOM.DBDataSource DBDataSourceLineT3 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLS");
                    Global.GFunc.SetNewLineForEditText(MTX03, DBDataSourceLineT3, 1, "");

                    //4th TAB
                    SAPbouiCOM.Matrix MTX04 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX04").Specific;
                    SAPbouiCOM.Item mtxItem = oform.Items.Item("MTX04");
                    mtxItem.Enabled = true;
                    MTX04.AutoResizeColumns();
                    SAPbouiCOM.DBDataSource DBDataSourceLineT4 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLQ");
                    Global.GFunc.SetNewLineForEditText(MTX04, DBDataSourceLineT4, 1, "");

                }

                //else if (pVal.BeforeAction && pVal.MenuUID == "FIL_ApprovalSts")
                // {
                //    string formUID = "FIL_FRM_MH_APRVLSR"; // Unique ID for the form
                //                                           // Check if the form is already open
                //    if (IsFormOpen(formUID))
                //    {
                //        Global.G_UI_Application.Forms.Item(formUID).Select();
                //        Global.G_UI_Application.StatusBar.SetText("Form is already open.",
                //            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                //        return;
                //    }

                //    ApprovalStatus activeForm = new ApprovalStatus();
                //    activeForm.Show();
                //    SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLSR");

                //    string currentUser = Application.SBO_Application.Company.UserName;

                //    //2nd Tab
                //    oform.Freeze(true);
                //    ((SAPbouiCOM.EditText)oform.Items.Item("ETATORZRF").Specific).Value = currentUser;
                //    ((SAPbouiCOM.EditText)oform.Items.Item("ETATORZRT").Specific).Value = currentUser;
                //    GridCheckBox(ref oform);
                //    oform.Freeze(false);
                //}


                else if (pVal.BeforeAction && pVal.MenuUID == "FIL_ApprovalDC")
                {
                    string formUID = "FIL_FRM_MH_APRVLDCR"; // Unique ID for the form
                                                           // Check if the form is already open
                    if (IsFormOpen(formUID))
                    {
                        Global.G_UI_Application.Forms.Item(formUID).Select();
                        Global.G_UI_Application.StatusBar.SetText("Form is already open.",
                            SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Warning);
                        return;
                    }

                    ApprovalDecision activeForm = new ApprovalDecision();
                    activeForm.Show();
                    SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APRVLDCR");

                    string currentUser = Application.SBO_Application.Company.UserName;

                    oform.Freeze(true);
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETAFROM").Specific).Value = currentUser;
                    ((SAPbouiCOM.EditText)oform.Items.Item("ETATO").Specific).Value = currentUser;
                    GridCheckBox(ref oform);
                    oform.Freeze(false);
                }

                //Matrix Add Mode
                else if (!pVal.BeforeAction && pVal.MenuUID == "1282")
                {
                    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                    string formtype = ofrm.UniqueID.ToString();
                    switch (formtype)
                    {
                        case "FIL_FRM_MH_APPTMPLT":

                            SAPbouiCOM.Form oform = (SAPbouiCOM.Form)Application.SBO_Application.Forms.Item("FIL_FRM_MH_APPTMPLT");
                            SAPbouiCOM.Matrix MTX01 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX01").Specific;
                            SAPbouiCOM.DBDataSource DBDataSourceLine = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLO");
                            Global.GFunc.SetNewLineForEditText(MTX01, DBDataSourceLine, 1, "");

                            GridCheckBox(ref oform);

                            SAPbouiCOM.Matrix MTX03 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX03").Specific;
                            MTX03.AutoResizeColumns();
                            SAPbouiCOM.DBDataSource DBDataSourceLineT3 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLS");
                            Global.GFunc.SetNewLineForEditText(MTX03, DBDataSourceLineT3, 1, "");

                            //4th TAB
                            SAPbouiCOM.Matrix MTX04 = (SAPbouiCOM.Matrix)oform.Items.Item("MTX04").Specific;
                            SAPbouiCOM.Item mtxItem = oform.Items.Item("MTX04");
                            mtxItem.Enabled = true;
                            MTX04.AutoResizeColumns();
                            SAPbouiCOM.DBDataSource DBDataSourceLineT4 = (SAPbouiCOM.DBDataSource)oform.DataSources.DBDataSources.Item("@FIL_MR_APPTMPLQ");
                            Global.GFunc.SetNewLineForEditText(MTX04, DBDataSourceLineT4, 1, "");


                            break;
                }
                }


                ////Find Record
                //else if (!pVal.BeforeAction && pVal.MenuUID == "1281")
                //{
                //    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                //    string formtype = ofrm.UniqueID.ToString();
                //    switch (formtype)
                //    {
                //        case "FIL_FRM_MH_APPTMPLT":
                //         //   DataLoad(ofrm);
                //            break;
                //    }
                //}


                ////First Record
                //else if (!pVal.BeforeAction && pVal.MenuUID == "1290")
                //{
                //    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                //    string formtype = ofrm.UniqueID.ToString();
                //    switch (formtype)
                //    {
                //        case "FIL_FRM_MH_APPTMPLT":
                //            DataLoad(ofrm);
                //            break;
                //    }
                //}

                ////Previous Record
                //else if (!pVal.BeforeAction && pVal.MenuUID == "1289")
                //{
                //    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                //    string formtype = ofrm.UniqueID.ToString();
                //    switch (formtype)
                //    {
                //        case "FIL_FRM_MH_APPTMPLT":
                //            DataLoad(ofrm);
                //            break;
                //    }
                //}
                //Next Record
                //else if (!pVal.BeforeAction && pVal.MenuUID == "1288")
                //{
                //    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                //    string formtype = ofrm.UniqueID.ToString();
                //    switch (formtype)
                //    {
                //        case "FIL_FRM_MH_APPTMPLT":

                //             DataLoad(ofrm);
                //            break;
                //    }
                //}
                ////Last Record
                //else if (!pVal.BeforeAction && pVal.MenuUID == "1291")
                //{
                //    SAPbouiCOM.Form ofrm = (SAPbouiCOM.Form)Application.SBO_Application.Forms.ActiveForm;
                //    string formtype = ofrm.UniqueID.ToString();
                //    switch (formtype)
                //    {
                //        case "FIL_FRM_MH_APPTMPLT":
                //                DataLoad(ofrm);

                //            break;
                //    }
                //}


            }

            catch (Exception ex)
            {
                Application.SBO_Application.MessageBox(ex.ToString(), 1, "Ok", "", "");
            }

           
        }

        private void GridCheckBox(ref SAPbouiCOM.Form oform)
        {
            SAPbouiCOM.Grid oGrid = (SAPbouiCOM.Grid)oform.Items.Item("GRID01").Specific;
            oGrid.DataTable.Clear();

           if( oform.UniqueID == "FIL_FRM_MH_APRVLSR" || oform.UniqueID == "FIL_FRM_MH_APRVLDCR")
            {
                string qStr = $"SELECT '' AS \"Selected\", \"Descr\" FROM \"OUTB\" WHERE \"TblNum\" in (25)";
                oGrid.DataTable.ExecuteQuery(qStr);

                // oGrid.Columns.Item("Selected").ForeColor
                oGrid.Columns.Item("Selected").Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;

                oGrid.Columns.Item("Descr").Editable = false;


                oGrid.Columns.Item("Selected").TitleObject.Caption = "";
                oGrid.Columns.Item("Descr").TitleObject.Caption = "";

                //oGrid.Columns.Item("UsedInObj").Visible = false;

            }
            else
            {
                string qStr = $"SELECT '' AS \"Selected\", \"TableName\", \"UsedInObj\" FROM \"OUTB\" WHERE \"TblNum\" in (25)";
                oGrid.DataTable.ExecuteQuery(qStr);

                // oGrid.Columns.Item("Selected").ForeColor
                oGrid.Columns.Item("Selected").Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox;

                oGrid.Columns.Item("TableName").Editable = false;
                oGrid.Columns.Item("UsedInObj").Editable = false;

                oGrid.Columns.Item("Selected").TitleObject.Caption = "";
                oGrid.Columns.Item("TableName").TitleObject.Caption = "";
                oGrid.Columns.Item("UsedInObj").TitleObject.Caption = "";
                //oGrid.Columns.Item("UsedInObj").Visible = false;
            }

            oGrid.AutoResizeColumns();

        }

        public bool IsFormOpen(string formUID)
        {
            try
            {
                foreach (SAPbouiCOM.Form form in Application.SBO_Application.Forms)
                {
                    if (form.UniqueID == formUID)
                    {
                        return true; // Form is already open (SAPbouiCOM.Form)Application.SBO_Application.Forms
                    }
                }
            }
            catch (Exception ex)
            {
                Global.G_UI_Application.StatusBar.SetText("Error checking form: " + ex.Message,
                   SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error);
            }
            return false; // Form is not open
        }
        private void CompanyConnection()
        {

            try
            {
                string sErrorMsg;
                string cookie;
                string connStr;
                // Global.ocomp.
                Global.oComp = new SAPbobsCOM.Company();
                cookie = Global.oComp.GetContextCookie();
                //    Global.oCompany = new SAPbobsCOM.Company();
                //   cookie =Global.oCompany.GetContextCookie();
                connStr = Application.SBO_Application.Company.GetConnectionContext(cookie);
                Global.oComp.SetSboLoginContext(connStr);
                ////   if (Global.CF.IsSAPHANA())
                ////  {
                ////   Global.oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB;
                //// }
                //// else
                //// {
                //Global.ocomp.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2019;
                // }
                // Global.oCompany.Connect();
                Global.G_UI_Application = Application.SBO_Application;
                Global.oComp = (SAPbobsCOM.Company)Application.SBO_Application.Company.GetDICompany(); // Reassign the ocomp with the session we conencted with sap b1
                                                                                                       // sErrorMsg = Global.oCompany.GetLastErrorDescription();
                Application.SBO_Application.StatusBar.SetText("Approval Addon Connected Successfully", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success);
            }
            catch
            {
                Application.SBO_Application.MessageBox(Global.oComp.GetLastErrorDescription().ToString(), 1, "OK", "", "");
            }
        }
        public void CreateMainMenu(string ParentMenuID, string MenuID, string MenuName, int Position, int imenutype, bool flgimg) // POP UP- PARENT
        {
            try
            {
                SAPbouiCOM.Menus oMenus = null; // Define a variable to "menus"
                SAPbouiCOM.MenuItem oMenuItem = null; // Define a variable to MenuItem

                oMenus = Application.SBO_Application.Menus;  // Assign a SAP menu

                SAPbouiCOM.MenuCreationParams oCreationPackage = null;   //Define a variable to menu creating parameter
                oCreationPackage = ((SAPbouiCOM.MenuCreationParams)(Application.SBO_Application.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)));
                oMenuItem = Application.SBO_Application.Menus.Item(ParentMenuID); // "43520" moudles'  //assign a Parent menu




                switch (imenutype)
                {
                    case 2:
                        {
                            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_POPUP;
                            break;
                        }
                    case 1:
                        {
                            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_STRING;
                            break;
                        }
                    case 3:
                        {
                            oCreationPackage.Type = SAPbouiCOM.BoMenuType.mt_SEPERATOR;
                            break;
                        }
                }

                oCreationPackage.UniqueID = MenuID;
                oCreationPackage.String = MenuName;
                oCreationPackage.Enabled = true;
                oCreationPackage.Position = Position;  //postion is integer and it start from 0 value

                //string path = System.IO.Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath).ToString();
                string path = System.IO.Path.GetDirectoryName(System.Windows.Forms.Application.ExecutablePath).ToString();
                //string Img = string.Concat(path, @"\BANKREC1.png");
                //oCreationPackage.Image = Img;
                if (flgimg == true)
                {
                    if (MenuID == "FIL_MN_QC")
                    {
                        string Bank = string.Concat(path, @"\OJ91D303.JPG");
                        oCreationPackage.Image = Bank;
                    }

                }
                oMenus = oMenuItem.SubMenus;

                try
                {
                    //  If the menu already exists this code will fail
                    oMenus.AddEx(oCreationPackage);
                }
                catch (Exception ex)
                {

                }
            }
            catch
            {

            }
        }


    }
}
