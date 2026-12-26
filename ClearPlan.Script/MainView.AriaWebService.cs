using System;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using ClearPlan.Core.Integration;
using ClearPlan.Core.Review;
using ClearPlan.Presentation.ViewModels;

namespace ClearPlan
{
    public partial class MainView
    {
        /// <summary>
        /// Sends the current report once through the ARIA Web Services (InsertDocument).
        /// Same preparation, confirmation, context check and receipts as the FHIR route; no automatic readback.
        /// </summary>
        private async Task SendReportThroughWebServiceAsync(AriaUploadConfiguration config,string configPath,ReviewSnapshot snapshot,
            ReviewWorkspaceViewModel workspace,string patientId,string interactiveUserId,string activePlanName,string patientLabel,
            string outputRoot,Action markAttempted,CancellationToken cancellation)
        {
            var endpoint=new Uri(config.GatewayUrl);
            // A missing API key is reported before the report is rendered.
            await config.LoadSecretAsync(configPath,cancellation);
            var report=await PrepareAriaReportAsync(snapshot,workspace,patientId,interactiveUserId,activePlanName,patientLabel,outputRoot,cancellation);
            var documentDateUtc=AriaDocumentDatePolicy.Calculate(report.CreatedUtc,DateTimeOffset.UtcNow,config.DocumentDateSafetyMinutes);
            var document=new AriaWebServiceDocument(patientId,snapshot.ActivePlanKey,activePlanName,interactiveUserId,config.GatewayUserDomain,
                config.DocumentTypeDisplay,report.Pdf,report.Title,report.CreatedUtc,documentDateUtc);
            var journal=await AriaFileWork.RunAsync(()=>new AriaUploadJournal(Path.Combine(outputRoot,"Receipts"),config.GatewayUrl,patientId,snapshot.ActivePlanKey),cancellation,j=>j.Dispose());
            try
            {
                cancellation.ThrowIfCancellationRequested();
                if(!AriaContextIsCurrent(snapshot,workspace,patientId,interactiveUserId,activePlanName)) throw new OperationCanceledException();
                string previous=journal.PreviousState=="Accepted"
                    ? "\nFür diesen Plan wurde bereits ein Bericht gesendet. Hiermit wird bewusst ein neuer Bericht angelegt.\n" : "";
                string dates=document.DocumentDateUtc!=document.CreatedUtc
                    ? "\nARIA-Dokumentdatum (UTC): "+document.DocumentDateUtc.ToString("yyyy-MM-dd HH:mm:ss 'Z'",CultureInfo.InvariantCulture)+
                        "\nBericht erstellt (UTC): "+document.CreatedUtc.ToString("yyyy-MM-dd HH:mm:ss 'Z'",CultureInfo.InvariantCulture)
                    : "";
                string confirmation="Diesen PDF-Bericht über die ARIA Web Services in ARIA ablegen?\n\n"+
                    patientLabel+"\nPlan: "+snapshot.PlanDisplayLabel+"\nDokumenttyp: "+document.DocumentType+
                    "\nTemplateName: "+document.TemplateName+"\nAutor: "+document.UserId+
                    "\nPDF: "+document.Title+"\nSHA-256: "+document.PdfSha256+dates+previous+
                    "\n\nDiese Aktion schreibt ein Dokument in die Patientenakte. Bestrahlungsplan und Dosis bleiben unverändert.";
                if(MessageBox.Show(Window.GetWindow(this),confirmation,"ClearPlan · ARIA-Versand bestätigen",MessageBoxButton.YesNo,
                    MessageBoxImage.Question,MessageBoxResult.No)!=MessageBoxResult.Yes)
                {ShowAriaStatus("ARIA-Versand abgebrochen. Vorbereitete PDF bleibt im Reportordner.",AnalysisStatusSeverity.Info);return;}
                cancellation.ThrowIfCancellationRequested();
                if(!AriaContextIsCurrent(snapshot,workspace,patientId,interactiveUserId,activePlanName)) throw new OperationCanceledException();
                // Persist intent before POST. A crash or uncertain answer blocks another attempt until it is reconciled.
                await AriaFileWork.RunAsync(()=>{journal.Record("Pending",document);return true;},CancellationToken.None);
                if(cancellation.IsCancellationRequested || !AriaContextIsCurrent(snapshot,workspace,patientId,interactiveUserId,activePlanName))
                {
                    await AriaFileWork.RunAsync(()=>{journal.Record("Rejected",document);return true;},CancellationToken.None);
                    throw new OperationCanceledException();
                }
                markAttempted();
                ShowAriaStatus("ARIA: Bericht wird einmalig gesendet …",AnalysisStatusSeverity.Info);
                AriaUploadResult result;
                using(var http=AriaCertificatePolicy.CreateClient(endpoint,config.GatewayCertificateSha256,config.TimeoutSeconds,config.GatewayWindowsAuthentication))
                {
                    var client=new AriaWebServiceClient(http,endpoint,ct=>config.LoadSecretAsync(configPath,ct),config.TimeoutSeconds,config.GatewayLocalTimeAsUtc);
                    result=await client.UploadAsync(document,cancellation);
                }
                string state=result.State==AriaUploadState.Sent ? "Accepted" : result.State==AriaUploadState.Rejected ? "Rejected" : "Uncertain";
                await AriaFileWork.RunAsync(()=>{journal.Record(state,document);return true;},CancellationToken.None);
                if(result.State==AriaUploadState.Sent)
                    ShowAriaStatus("ARIA hat den Bericht angenommen. Er wurde nicht zurückgelesen: bitte in den Dokumenten des Patienten prüfen.",AnalysisStatusSeverity.Success);
                else if(result.State==AriaUploadState.Rejected)
                    ShowAriaStatus(result.Message,AnalysisStatusSeverity.Error);
                else
                    ShowAriaStatus("ARIA-Ergebnis unklar ("+result.ProcessingStageCode+"). Nicht erneut senden; Patientenakte und gespeicherten Beleg prüfen.",AnalysisStatusSeverity.Warning);
            }
            finally{AriaFileWork.DisposeLater(journal);}
        }
    }
}
