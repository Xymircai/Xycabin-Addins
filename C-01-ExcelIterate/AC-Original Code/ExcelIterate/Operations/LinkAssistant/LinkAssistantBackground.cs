using System;
using System.Collections.Concurrent;
using System.Threading;
using System.Threading.Tasks;

namespace Excel_Iterate
{
    // Workbook proxies stay on the STA that owns their automation session.
    internal sealed class LinkAssistantBackground : IDisposable
    {
        private readonly BlockingCollection<Action> requests = new BlockingCollection<Action>();
        private readonly BlockingCollection<Action<object, Action>> wpsRequests = new BlockingCollection<Action<object, Action>>();
        private readonly CancellationTokenSource wpsCancellation = new CancellationTokenSource();
        private readonly TaskCompletionSource<object> stopped = new TaskCompletionSource<object>();
        private HiddenWorkbookApplication host;
        private Task wps;
        private int closing;

        internal LinkAssistantBackground()
        {
            var thread = new Thread(Run) { IsBackground = true, Name = "Link Assistant worker" };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }

        internal Task Stopped { get { return stopped.Task; } }

        internal Task Execute(Action action)
        {
            var result = new TaskCompletionSource<object>();
            requests.Add(() => Complete(result, action));
            return result.Task;
        }

        internal Task ExecuteStage(HiddenWorkbookApplication.HostIdentity identity, Action<object, Action> operation,
            Action<string, string> trace)
        {
            return Execute(() =>
            {
                if (!identity.IsWps)
                {
                    if (host == null)
                    {
                        host = new HiddenWorkbookApplication(identity);
                        trace("后台表格进程", host.ProcessId.ToString());
                    }
                    operation(host.Application, null);
                    return;
                }

                if (wps == null)
                {
                    var session = new WpsBackgroundSession(message =>
                    {
                        Connect.Log("链接助手 " + message);
                        trace("后台 WPS", message);
                    });
                    wps = Task.Factory.StartNew(() => session.Run(ServeWpsRequests, wpsCancellation.Token, identity.ProcessId),
                        CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
                }

                var result = new TaskCompletionSource<object>();
                wpsRequests.Add((application, pump) => Complete(result, () => operation(application, pump)));
                Task finished = Task.WhenAny(result.Task, wps).GetAwaiter().GetResult();
                finished.GetAwaiter().GetResult();
                if (!result.Task.IsCompleted) throw new InvalidOperationException("后台 WPS 在处理暂存工作簿前已退出。");
                result.Task.GetAwaiter().GetResult();
            });
        }

        private static void Complete(TaskCompletionSource<object> result, Action action)
        {
            try { action(); result.SetResult(null); }
            catch (Exception error) { result.SetException(error); }
        }

        private void ServeWpsRequests(object application, Action pump)
        {
            dynamic app = application;
            app.AskToUpdateLinks = false;
            app.AutomationSecurity = 3;
            while (!wpsRequests.IsCompleted && !wpsCancellation.IsCancellationRequested)
            {
                Action<object, Action> request;
                if (wpsRequests.TryTake(out request, 40)) request(application, pump);
                pump();
            }
        }

        internal void CancelWps()
        {
            if (Volatile.Read(ref closing) == 0) wpsCancellation.Cancel();
        }

        private void Run()
        {
            try
            {
                foreach (var work in requests.GetConsumingEnumerable()) work();
                wpsRequests.CompleteAdding();
                if (wps != null)
                    try { wps.GetAwaiter().GetResult(); }
                    catch (OperationCanceledException) { if (!wpsCancellation.IsCancellationRequested) throw; }
                if (host != null) host.Dispose();
                stopped.SetResult(null);
            }
            catch (Exception error) { stopped.SetException(error); }
            finally
            {
                requests.Dispose();
                wpsRequests.Dispose();
                wpsCancellation.Dispose();
            }
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref closing, 1) == 0) requests.CompleteAdding();
        }
    }
}
