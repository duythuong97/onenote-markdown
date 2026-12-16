// Signatures as read from Microsoft.Office.Interop.OneNote 15.0, so Interop.cs can be type-checked without Office.
using System;

namespace Microsoft.Office.Interop.OneNote
{
    public enum HierarchyScope { hsPages = 4 }
    public enum PageInfo { piBasic = 0, piBinaryData = 1 }
    public enum XMLSchema { xs2013 = 2 }
    public enum NewPageStyle { npsDefault = 0 }
    public enum CreateFileType { cftNotebook = 1, cftFolder = 2, cftSection = 3 }

    public interface IApplication
    {
        void OpenHierarchy(string bstrPath, string bstrRelativeToObjectID, out string pbstrObjectID, CreateFileType cftIfNotExist);
        void DeleteHierarchy(string bstrObjectID, DateTime dateExpectedLastModified, bool deletePermanently);
        void UpdateHierarchy(string bstrChangesXmlIn, XMLSchema xsSchema);
        void GetHierarchy(string bstrStartNodeID, HierarchyScope hsScope, out string pbstrHierarchyXmlOut, XMLSchema xsSchema);
        void CreateNewPage(string bstrSectionID, out string pbstrPageID, NewPageStyle npsNewPageStyle);
        void GetPageContent(string bstrPageID, out string pbstrPageXmlOut, PageInfo pageInfoToExport, XMLSchema xsSchema);
        void UpdatePageContent(string bstrPageChangesXmlIn, DateTime dateExpectedLastModified, XMLSchema xsSchema, bool force);
        void DeletePageContent(string bstrPageID, string bstrObjectID, DateTime dateExpectedLastModified, bool force);
        void NavigateTo(string bstrHierarchyObjectID, string bstrObjectID, bool fNewWindow);
        void GetHyperlinkToObject(string bstrHierarchyID, string bstrPageContentObjectID, out string pbstrHyperlinkOut);
    }
}
