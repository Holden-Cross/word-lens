using System;
using WordLens.Word;

namespace WordLens.AddIn {
    public partial class ThisAddIn {
        private WordController controller;

        private void ThisAddIn_Startup(object sender, EventArgs e) {
            controller = new WordController(Application);
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e) {
            controller?.Dispose();
            controller = null;
        }

        // Called by the VSTO-generated host initialization code.
        private void InternalStartup() {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }
    }
}