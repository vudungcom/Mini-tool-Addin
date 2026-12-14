using Inventor;
using System;
using System.Collections.Generic;
using System.IO;

namespace OpenCadDrawingAddin.Logic
{
    /// <summary>
    /// [NEW v2.4] Name Update: dong bo iProperties > Project > Part Number = ten file (khong duoi).
    /// Ap dung cho file dang mo (Part/Assembly) va tat ca Part/Assembly con ben trong.
    /// Neu file dang check in Vault (read-only) thi dung lenh cua Vault add-in de
    /// check out -> sua -> save -> check in lai.
    /// Bo qua: Content Center, file thu vien (Library), file khong ton tai tren dia.
    /// </summary>
    public static class PartNumberSyncLogic
    {
        public class SyncResult
        {
            public int Updated;
            public int AlreadyOk;
            public List<string> Skipped = new List<string>();   // read-only, khong check out duoc
            public List<string> Failed = new List<string>();    // loi khi save
            public int CheckedOut;
            public bool CheckinNotDone;                         // co file da check out nhung chua check in lai duoc
        }

        // Ten lenh cua Inventor Vault add-in
        private const string CMD_CHECKOUT_TOP = "VaultCheckoutTop";
        private const string CMD_CHECKOUT_SEL = "VaultCheckout";
        private const string CMD_CHECKIN_TOP = "VaultCheckinTop";
        private const string CMD_CHECKIN_SEL = "VaultCheckin";

        public static SyncResult Run(Inventor.Application app, Document topDoc)
        {
            var result = new SyncResult();

            // 1. Gom tat ca tai lieu Part/Assembly (khong trung lap)
            var docs = new List<Document>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            AddDoc(topDoc, docs, seen);
            try
            {
                foreach (Document d in topDoc.AllReferencedDocuments) AddDoc(d, docs, seen);
            }
            catch { }

            // 2. Loc ra nhung file can sua Part Number
            var targets = new List<Document>();
            foreach (Document d in docs)
            {
                try
                {
                    if (IsContentCenter(d) || IsLibraryFile(app, d.FullFileName)) continue;
                    string fileName = GetFileNameNoExt(d.FullFileName);
                    if (string.IsNullOrEmpty(fileName)) continue;
                    if (string.Equals(GetPartNumber(d), fileName, StringComparison.Ordinal))
                    {
                        result.AlreadyOk++;
                        continue;
                    }
                    targets.Add(d);
                }
                catch { }
            }
            if (targets.Count == 0) return result;

            // 3. Check out tu Vault nhung file dang read-only (dang check in)
            var readOnly = targets.FindAll(d => IsReadOnly(d.FullFileName));
            var checkedOutByUs = new List<Document>();
            if (readOnly.Count > 0)
            {
                VaultExecute(app, topDoc, readOnly, CMD_CHECKOUT_TOP, CMD_CHECKOUT_SEL);
                foreach (Document d in readOnly)
                    if (!IsReadOnly(d.FullFileName)) checkedOutByUs.Add(d);
                result.CheckedOut = checkedOutByUs.Count;
            }

            // 4. Sua Part Number + save
            foreach (Document d in targets)
            {
                string path = d.FullFileName;
                if (IsReadOnly(path))
                {
                    result.Skipped.Add(System.IO.Path.GetFileName(path));
                    continue;
                }
                try
                {
                    SetPartNumber(d, GetFileNameNoExt(path));
                    d.Save2(false);
                    result.Updated++;
                }
                catch (Exception ex)
                {
                    result.Failed.Add(System.IO.Path.GetFileName(path) + ": " + ex.Message);
                    LicenseHelper.WriteLog("Name Update - set Part Number failed: " + path, ex);
                }
            }

            // 5. Check in lai nhung file minh da check out
            if (checkedOutByUs.Count > 0)
            {
                VaultExecute(app, topDoc, checkedOutByUs, CMD_CHECKIN_TOP, CMD_CHECKIN_SEL);
                foreach (Document d in checkedOutByUs)
                    if (!IsReadOnly(d.FullFileName)) { result.CheckinNotDone = true; break; }
            }

            return result;
        }

        /// <summary>
        /// Chay lenh Vault add-in cho danh sach file:
        /// - file dang mo (top) -> lenh "...Top"
        /// - file con trong assembly -> chon occurrence tuong ung roi chay lenh theo selection
        /// </summary>
        private static void VaultExecute(Inventor.Application app, Document topDoc, List<Document> list,
            string topCmd, string selCmd)
        {
            bool hasTop = false;
            var children = new List<Document>();
            foreach (Document d in list)
            {
                if (string.Equals(d.FullFileName, topDoc.FullFileName, StringComparison.OrdinalIgnoreCase)) hasTop = true;
                else children.Add(d);
            }

            if (hasTop)
            {
                try { topDoc.SelectSet.Clear(); } catch { }
                ExecCommand(app, topCmd);
                // Lenh Top co the da xu ly luon ca file con -> chi lam tiep nhung file chua doi trang thai
                bool wantWritable = (topCmd == CMD_CHECKOUT_TOP);
                children = children.FindAll(d => IsReadOnly(d.FullFileName) == wantWritable);
            }

            if (children.Count == 0 || topDoc.DocumentType != DocumentTypeEnum.kAssemblyDocumentObject) return;

            try
            {
                AssemblyDocument adoc = (AssemblyDocument)topDoc;
                SelectSet ss = adoc.SelectSet;
                ss.Clear();
                foreach (Document d in children)
                {
                    try
                    {
                        ComponentOccurrencesEnumerator occs =
                            adoc.ComponentDefinition.Occurrences.get_AllReferencedOccurrences(d);
                        if (occs != null && occs.Count > 0) ss.Select(occs[1]);
                    }
                    catch { }
                }
                if (ss.Count > 0) ExecCommand(app, selCmd);
                try { ss.Clear(); } catch { }
            }
            catch (Exception ex)
            {
                LicenseHelper.WriteLog("Name Update - Vault command failed: " + selCmd, ex);
            }
        }

        private static bool ExecCommand(Inventor.Application app, string name)
        {
            try
            {
                ControlDefinition cd = app.CommandManager.ControlDefinitions[name];
                if (cd == null) return false;
                cd.Execute2(true);
                System.Windows.Forms.Application.DoEvents();
                return true;
            }
            catch (Exception ex)
            {
                LicenseHelper.WriteLog("Name Update - cannot run Vault command: " + name, ex);
                return false;
            }
        }

        private static void AddDoc(Document d, List<Document> docs, HashSet<string> seen)
        {
            try
            {
                if (d == null) return;
                if (d.DocumentType != DocumentTypeEnum.kPartDocumentObject &&
                    d.DocumentType != DocumentTypeEnum.kAssemblyDocumentObject) return;
                string path = d.FullFileName;
                if (string.IsNullOrEmpty(path) || !System.IO.File.Exists(path)) return;
                if (seen.Add(path)) docs.Add(d);
            }
            catch { }
        }

        private static string GetFileNameNoExt(string fullPath)
        {
            try { return System.IO.Path.GetFileNameWithoutExtension(fullPath); }
            catch { return null; }
        }

        private static Property GetPartNumberProp(Document d)
        {
            return d.PropertySets["Design Tracking Properties"]["Part Number"];
        }

        private static string GetPartNumber(Document d)
        {
            try { return Convert.ToString(GetPartNumberProp(d).Value) ?? ""; }
            catch { return ""; }
        }

        private static void SetPartNumber(Document d, string value)
        {
            GetPartNumberProp(d).Value = value;
        }

        private static bool IsReadOnly(string path)
        {
            try { return (System.IO.File.GetAttributes(path) & FileAttributes.ReadOnly) == FileAttributes.ReadOnly; }
            catch { return true; }
        }

        private static bool IsContentCenter(Document d)
        {
            try
            {
                if (d.DocumentType == DocumentTypeEnum.kPartDocumentObject)
                    return ((PartDocument)d).ComponentDefinition.IsContentMember;
            }
            catch { }
            return false;
        }

        private static bool IsLibraryFile(Inventor.Application app, string path)
        {
            try
            {
                LocationTypeEnum type;
                string name;
                bool inProject = app.DesignProjectManager.IsFileInActiveProject(path, out type, out name);
                return inProject && type == LocationTypeEnum.kLibraryLocation;
            }
            catch { return false; }
        }
    }
}
