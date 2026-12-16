using System;
using Microsoft.Office.Interop.OneNote;

namespace OneNoteMarkdown
{
    // Early bound through the interop assembly that ships with Office: late-bound (IDispatch) calls
    // from .NET fail with TYPE_E_LIBNOTREGISTERED on some Click-to-Run installs.
    public class ComOneNote : IOneNote
    {
        readonly IApplication app;

        ComOneNote(IApplication app) { this.app = app; }

        public static ComOneNote Connect()
        {
            Type type = Type.GetTypeFromProgID("OneNote.Application");
            if (type == null) throw new InvalidOperationException("Không tìm thấy OneNote desktop trên máy này.");
            return new ComOneNote((IApplication)Activator.CreateInstance(type));
        }

        public string Hierarchy(string startId)
        {
            string xml;
            app.GetHierarchy(startId, HierarchyScope.hsPages, out xml, XMLSchema.xs2013);
            return xml;
        }

        public string PageContent(string pageId, bool withImages)
        {
            string xml;
            app.GetPageContent(pageId, out xml, withImages ? PageInfo.piBinaryData : PageInfo.piBasic, XMLSchema.xs2013);
            return xml;
        }

        public string CreatePage(string sectionId)
        {
            string pageId;
            app.CreateNewPage(sectionId, out pageId, NewPageStyle.npsDefault);
            return pageId;
        }

        public string Open(string parentId, string name, bool section)
        {
            string id;
            app.OpenHierarchy(name, parentId, out id, section ? CreateFileType.cftSection : CreateFileType.cftFolder);
            return id;
        }

        public void DeletePage(string pageId) { app.DeleteHierarchy(pageId, DateTime.MinValue, false); }
        public void UpdateHierarchy(string xml) { app.UpdateHierarchy(xml, XMLSchema.xs2013); }
        public void Update(string pageXml)
        {
            try { app.UpdatePageContent(pageXml, DateTime.MinValue, XMLSchema.xs2013, false); }
            catch (System.Runtime.InteropServices.COMException e)
            {
                // hrAppInModalUI
                if (e.ErrorCode != unchecked((int)0x80042030)) throw;
                throw new InvalidOperationException("OneNote đang mở một hộp thoại. Đóng hộp thoại đó rồi thử lại.", e);
            }
        }
        public void Delete(string pageId, string objectId) { app.DeletePageContent(pageId, objectId, DateTime.MinValue, false); }
        public void Navigate(string pageId, string objectId) { app.NavigateTo(pageId, objectId, false); }

        public string Link(string pageId, string objectId)
        {
            string link;
            app.GetHyperlinkToObject(pageId, objectId, out link);
            return link;
        }
    }
}
