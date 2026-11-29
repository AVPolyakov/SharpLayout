using System;
using System.Collections.Generic;
using System.IO;
using PdfSharp;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using SharpLayout.NativePdf;

namespace SharpLayout
{
    public class Document
    {
        public static bool CollectCallerInfo;

        public List<Func<SectionGroup>> SectionGroups { get; } = new List<Func<SectionGroup>>();

        public Section Add(Section section)
        {
            return Add(new SectionGroup()).Add(section);
        }

        public SectionGroup Add(SectionGroup sectionGroup)
        {
            Add(() => sectionGroup);
            return sectionGroup;
        }

        public void Add(Func<SectionGroup> sectionGroup)
        {
            SectionGroups.Add(sectionGroup);
        }

        public bool CellsAreHighlighted { get; set; }

        public bool R1C1AreVisible { get; set; }

        public bool ParagraphsAreHighlighted { get; set; }

        public bool CellLineNumbersAreVisible { get; set; }

	    public bool ExpressionVisible { get; set; }
        
        public byte[] CreatePdf()
        {
            var minimalPdfDocument = new MinimalPdfDocument();

            Render(minimalPdfDocument);
            
            using (var stream = new MemoryStream())
            {
                minimalPdfDocument.Save(stream);
                return stream.ToArray();
            }
        }

        private void Render(MinimalPdfDocument minimalPdfDocument)
        {
            foreach (var sectionGroupFunc in SectionGroups)
            {
                var sectionGroup = sectionGroupFunc();
                
                if (sectionGroup.Sections.Count == 0) 
                    continue;

                var page = minimalPdfDocument.AddPage();
                page.Orientation = sectionGroup.Sections[0].PageSettings.Orientation;

                TableRenderer.Draw(
                    new NativePdfGraphics(page, minimalPdfDocument),
                    (pageIndex, action, section) =>
                    {
                        var page2 = minimalPdfDocument.AddPage();
                        page2.Orientation = section.PageSettings.Orientation;
                        action(new NativePdfGraphics(page2, minimalPdfDocument));
                    },
                    this, 
                    GraphicsType.Pdf, 
                    sectionGroup, 
                    AllPageFilter.Instance);
            }
        }
        
        public string SavePdf(string path)
        {
            File.WriteAllBytes(path, CreatePdf());
            return path;
        }
    }
}