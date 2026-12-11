using System;
using System.IO;
using System.Threading;

namespace OutlookMailTicker
{
    internal static class OutlookPaneWorker
    {
        internal const string Switch = OutlookPaneProtocol.WorkerSwitch;

        internal static void Run()
        {
            if (!Console.IsInputRedirected || !Console.IsOutputRedirected)
                return;

            try
            {
                using (Stream input = Console.OpenStandardInput())
                using (Stream output = Console.OpenStandardOutput())
                    Serve(input, output, mail => new OutlookReader().ReadConversation(mail, CancellationToken.None));
            }
            catch (IOException) { }
            catch (InvalidDataException) { }
            catch (ArgumentException) { }
            catch (UnauthorizedAccessException) { }
        }

        internal static void Serve(Stream input, Stream output, Func<MailPreview, OutlookConversationSnapshot> read)
        {
            Tuple<string, string> request;
            bool firstRequest = true;
            while ((request = OutlookPaneProtocol.ReadRequest(input, firstRequest)) != null)
            {
                firstRequest = false;
                PaneConversation response;
                try
                {
                    response = ConvertConversation(read(new MailPreview { EntryId = request.Item1, StoreId = request.Item2 }));
                }
                catch (Exception)
                {
                    response = PaneConversation.Message("Не удалось загрузить переписку Outlook.");
                }

                try
                {
                    OutlookPaneProtocol.WriteConversation(output, response);
                }
                catch (InvalidDataException)
                {
                    OutlookPaneProtocol.WriteConversation(output,
                        PaneConversation.Message("Переписка слишком большая для панели."));
                }
            }
        }

        private static PaneConversation ConvertConversation(OutlookConversationSnapshot snapshot)
        {
            if (snapshot == null || snapshot.Nodes.Length == 0)
                return PaneConversation.Message("Переписка для этого письма недоступна.");
            if (snapshot.Nodes.Length > OutlookPaneProtocol.MaximumNodes)
                return PaneConversation.Message("Переписка слишком большая для панели.");

            var nodes = new PaneMessage[snapshot.Nodes.Length];
            for (int index = 0; index < nodes.Length; index++)
            {
                OutlookConversationNode node = snapshot.Nodes[index];
                MailPreview mail = node.Message;
                nodes[index] = new PaneMessage(node.Id, node.ParentId, mail.EntryId, mail.StoreId, mail.Sender,
                    mail.Subject, TickerFolder.DisplayName(mail.FolderName), mail.Received, (PaneDirection)node.Direction,
                    node.IsUnread, node.IsReadConfirmed, node.ParentFromHeader, node.ParentInferred);
            }
            return new PaneConversation("", nodes, snapshot.SelectedId, snapshot.ReplyToId,
                (PaneReplyStatus)snapshot.ReplyToStatus, snapshot.IsPartial);
        }
    }
}
