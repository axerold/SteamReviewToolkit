using System;
using Microsoft.Office.Tools;
using Microsoft.VisualStudio.Tools.Applications.Runtime;
using Interop = Microsoft.Office.Interop.Word;

namespace SteamReviewToolkit.AddIn
{
    [StartupObject(0)]
    public sealed partial class ThisAddIn : AddInBase
    {
        internal Interop.Application Application;
        internal CustomTaskPaneCollection CustomTaskPanes;
        private readonly Microsoft.Office.Tools.Word.ApplicationFactory factory;

        public ThisAddIn(Microsoft.Office.Tools.Word.ApplicationFactory factory, IServiceProvider serviceProvider)
            : base(factory, serviceProvider, "AddIn", "ThisAddIn")
        {
            this.factory = factory;
        }

        protected override void Initialize()
        {
            base.Initialize();
            Application = GetHostItem<Interop.Application>(typeof(Interop.Application), "Application");
            CustomTaskPanes = factory.CreateCustomTaskPaneCollection(null, null, "CustomTaskPanes", "CustomTaskPanes", this);
        }

        protected override void FinishInitialization()
        {
            InternalStartup();
            OnStartup();
        }
    }
}
