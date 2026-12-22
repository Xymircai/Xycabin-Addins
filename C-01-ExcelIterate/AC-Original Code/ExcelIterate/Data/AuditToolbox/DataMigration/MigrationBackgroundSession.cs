using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

namespace Excel_Iterate
{
    internal sealed class MigrationBackgroundSession
    {
        private volatile MigrationProgress progress = new MigrationProgress("正在启动独立的 WPS 后台会话…", true);

        // Progress belongs to the copy workflow. The shared session owns the WPS process and STA.
        internal static IEnumerable<MigrationProgress> Run(Func<object, IEnumerable<MigrationProgress>> operation, CancellationToken cancellation)
        {
            var session = new MigrationBackgroundSession();
            var host = new WpsBackgroundSession(message => Connect.Log("复制" + message), 2000);
            var task = Task.Factory.StartNew(() => host.Run((application, pump) => session.Execute(operation(application), pump), cancellation),
                CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
            while (!task.IsCompleted) yield return session.progress;
            task.GetAwaiter().GetResult();
        }

        // Pure managed background runner (no WPS process): used when PasteLinks
        // preflight inspects unencrypted .xlsx/.xlsm packages directly.
        internal static IEnumerable<MigrationProgress> RunManaged(Func<IEnumerable<MigrationProgress>> operation, CancellationToken cancellation)
        {
            var session = new MigrationBackgroundSession { progress = new MigrationProgress("正在预检工作簿…", true) };
            var task = Task.Factory.StartNew(delegate
            {
                var report = Stopwatch.StartNew();
                foreach (var step in operation())
                {
                    cancellation.ThrowIfCancellationRequested();
                    if (step.Pause || report.ElapsedMilliseconds >= 100)
                    {
                        session.progress = new MigrationProgress(step.Message, true);
                        report.Restart();
                    }
                }
            }, CancellationToken.None, TaskCreationOptions.LongRunning, TaskScheduler.Default);
            while (!task.IsCompleted) yield return session.progress;
            task.GetAwaiter().GetResult();
        }

        private void Execute(IEnumerable<MigrationProgress> operation, Action pumpMessages)
        {
            var pump = Stopwatch.StartNew();
            var report = Stopwatch.StartNew();
            foreach (var step in operation)
            {
                if (step.Pause || report.ElapsedMilliseconds >= 200)
                {
                    progress = new MigrationProgress(step.Message, true);
                    report.Restart();
                }
                if (step.Pause || pump.ElapsedMilliseconds >= 40)
                {
                    pumpMessages();
                    pump.Restart();
                }
            }
        }
    }
}
