using System;
using System.Collections.Concurrent;
using System.Threading;
using System.Threading.Tasks;

namespace Excel_Iterate
{
    // All COM objects created for staged workbooks stay on this STA.
    internal sealed class LinkAssistantBackground : IDisposable
    {
        private readonly BlockingCollection<Action> requests = new BlockingCollection<Action>();
        private readonly TaskCompletionSource<object> stopped = new TaskCompletionSource<object>();
        private HiddenWorkbookApplication host;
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
            requests.Add(() =>
            {
                try { action(); result.SetResult(null); }
                catch (Exception error) { result.SetException(error); }
            });
            return result.Task;
        }

        internal object StageApplication(HiddenWorkbookApplication.HostIdentity identity, Action<string, string> trace)
        {
            if (host == null)
            {
                host = new HiddenWorkbookApplication(identity);
                trace("后台表格进程", host.ProcessId.ToString());
            }
            return host.Application;
        }

        private void Run()
        {
            try
            {
                foreach (var work in requests.GetConsumingEnumerable()) work();
                if (host != null) host.Dispose();
                stopped.SetResult(null);
            }
            catch (Exception error) { stopped.SetException(error); }
            finally { requests.Dispose(); }
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref closing, 1) == 0) requests.CompleteAdding();
        }
    }
}
