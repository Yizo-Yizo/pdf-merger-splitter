using System.Threading.Channels;
using PDFMergerSplitter.Interfaces;

namespace PDFMergerSplitter.Services
{
    public class BackgroundTaskQueue : IBackgroundTaskQueue
    {
        private readonly Channel<Func<IServiceProvider, CancellationToken, ValueTask>> _queue;

        public BackgroundTaskQueue(IConfiguration configuration)
        {
            int capacity = configuration.GetValue<int>("BackgroundTaskQueueCapacity", 100);
            _queue = Channel.CreateBounded<Func<IServiceProvider, CancellationToken, ValueTask>>(
                new BoundedChannelOptions(capacity) { FullMode = BoundedChannelFullMode.Wait });
        }

        public async ValueTask QueueBackgroundWorkItemAsync(Func<IServiceProvider, CancellationToken, ValueTask> workItem)
        {
            if (workItem == null) throw new ArgumentNullException(nameof(workItem));
            await _queue.Writer.WriteAsync(workItem);
        }

        public async ValueTask<Func<IServiceProvider, CancellationToken, ValueTask>> DequeueAsync(CancellationToken cancellationToken)
        {
            var workItem = await _queue.Reader.ReadAsync(cancellationToken);
            return workItem;
        }
    }
}
