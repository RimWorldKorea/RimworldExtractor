using System.Collections.Concurrent;
using System.Runtime.CompilerServices;


namespace RimExtractorCore;

public interface ILogPrinter
{
    /// <summary>기본 로그 색상입니다.</summary>
    public string DefaultColor { get; }

    /// <summary>로그창을 비웁니다.</summary>
    public void Clear();

    /// <summary>position 위치의 로그를 지웁니다. (0은 마지막 줄, 이전 줄은 -1, -2...)</summary>
    public void Remove(int position = 0);

    /// <summary>마지막 줄에 로그를 출력합니다.</summary>
    public void Append(string message, string color = "White");

    /// <summary>position 위치에 로그를 끼워넣습니다. (0은 마지막 줄 다음, 이전 위치는 -1, -2...)</summary>
    public void Insert(string message, int position = 0, string color = "White");

    /// <summary>마지막 로그를 교체합니다.</summary>
    public void ReplaceLast(string message, string color = "White");

    /// <summary>position 위치의 로그를 교체합니다. (0은 마지막 줄, 이전 줄은 -1, -2...)</summary>
    public void Replace(string message, int position = 0, string color = "White");

    /// <summary>활성 핀의 메시지나 색상 변경을 출력기에 알립니다.</summary>
    public void NotifyPinUpdated(LogPin pin);
    
    /// <summary>가장 마지막 줄에 고정되는 로그를 출력합니다.</summary>
    /// <returns>이 핀을 Dispose 할 때까지 고정이 유지됩니다. 이미 활성 핀이 있으면 null을 반환합니다.</returns>
    public LogPin? Pin(string message, string color = "White");

    /// <summary>등록된 핀을 강제 해제합니다.</summary>
    public void UnPin();
    
    /// <summary>특정 핀을 해제합니다.</summary>
    public void UnPin(LogPin pin);
}

public sealed class LogPin : IDisposable
{
    private ILogPrinter? _owner;
    private string _message;
    private string _color;
    private bool _disposed;

    public string Message
    {
        get => _message;
        set
        {
            if (_disposed || _message == value) return;
            _message = value;
            NotifyUpdated();
        }
    }

    public string Color
    {
        get => _color;
        set
        {
            if (_disposed || _color == value) return;
            _color = value;
            NotifyUpdated();
        }
    }

    public LogPin(ILogPrinter? owner, string message, string color = "White")
    {
        _owner = owner;
        _message = message;
        _color = color;
    }

    /// <summary>메시지와 색상을 한 번에 갱신합니다.</summary>
    /// <todo>아마 필요 없을 것이다.</todo>
    public void Update(string message, string? color = null)
    {
        if (_disposed) return;
        _message = message;
        if (color != null) _color = color;
        NotifyUpdated();
    }

    /// <summary>현재 핀의 상태 변경을 출력기에 알립니다.</summary>
    public void NotifyUpdated()
    {
        if (_disposed) return;
        _owner?.NotifyPinUpdated(this);
    }
    
    public void Dispose()
    {
        if (_disposed) return;
        _disposed = true;

        var owner = _owner;
        _owner = null;
        owner?.UnPin(this);
    }
}

public static class Log
{
    private static ILogPrinter _out = new ConsoleLogPrinter();
    
    public static ILogPrinter Out
    {
        private get => _out;
        set => _out = value ?? new ConsoleLogPrinter();
    }

    public static string GetOutName() => _out.GetType().Name;
    
    public static IEnumerable<string> Messages => _logQueue;
        
    private static readonly ConcurrentQueue<string> _logQueue = new();
    private const int MAX_COUNT = 10000;
        
    private static readonly ConcurrentDictionary<string, string> _cachedFileName = new();
    private static string? _lastRawMessage;

    private static string FormatMessage(string message, bool hideTrace, string filePath, string memberName)
    {
        if (hideTrace) return message;
        string fileName = _cachedFileName.GetOrAdd(filePath, path => Path.GetFileNameWithoutExtension(path));
        return $"{fileName}\\{memberName}::{message}";
    }
    
    /// <summary>기본 공통 로그 메서드입니다.</summary>
    /// <param name="message">출력할 메시지입니다.</param>
    /// <param name="colorHexOrName">출력 메시지 색상입니다. 자체적으로 색을 넣도록 되어있진 않고, 실제 출력 모듈이 참고할 태그로 가공됩니다.</param>
    /// <param name="hideTrace">로그에 자동으로 주입되는 호출자 정보를 숨깁니다.</param>
    /// <param name="filePath">호출자의 파일 경로입니다. 컴파일 시점에 자동으로 결정됩니다.</param>
    /// <param name="memberName">호출자의 이름입니다. 컴파일 시점에 자동으로 결정됩니다.</param>
    public static void Default(string message, string colorHexOrName = "White", bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
    {
        string formatted = FormatMessage(message, hideTrace, filePath, memberName);
        Volatile.Write(ref _lastRawMessage, message);

        Out.Append(formatted, colorHexOrName);
        StoreMessage(formatted);
    }
        
    /// <summary>빨간색 로그입니다.</summary>
    public static void Err(string message, bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "") 
        => Default(message, "Tomato", hideTrace, filePath, memberName);
        
    /// <summary>노란색 로그입니다.</summary>
    public static void Wrn(string message, bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "") 
        => Default(message, "Gold", hideTrace, filePath, memberName);
        
    /// <summary>하얀색 로그입니다.</summary>
    public static void Msg(string message, bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
        => Default(message, "White", hideTrace, filePath, memberName );
        
    /// <summary>초록색 로그입니다.</summary>
    public static void Good(string message, bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
        => Default(message, "LimeGreen", hideTrace, filePath, memberName );
        
    /// <summary>연속된 중복 로그 요청을 무시하는 Err입니다.</summary>
    public static void ErrOnce(string message, bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
    {
        if (message.Equals(_logQueue.LastOrDefault())) return;
        Err(message, hideTrace, filePath, memberName);
    }
        
    /// <summary>연속된 중복 로그 요청을 무시하는 Wrn입니다.</summary>
    public static void WrnOnce(string message, bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
    {
        if (message.Equals(_logQueue.LastOrDefault())) return;
        Wrn(message, hideTrace, filePath, memberName);
    }
        
    /// <summary>로그창을 비웁니다.</summary>
    public static void Clear() => Out.Clear();
    
    /// <summary>position 위치의 로그를 지웁니다. (0은 마지막 줄, 이전 줄은 -1, -2...)</summary>
    public static void Remove(int position = 0) => Out.Remove(position);
    
    /// <summary>position 위치에 로그를 끼워넣습니다. (0은 마지막 줄 다음, 이전 위치는 -1, -2...)</summary>
    public static void Insert(string message, int position = 0, string colorHexOrName = "White", bool hideTrace = false,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
    {
        string formatted = FormatMessage(message, hideTrace, filePath, memberName);
        Out.Insert(formatted, position, colorHexOrName);
    }
    
    /// <summary>마지막 로그의 내용을 message로 대체합니다.</summary>
    public static void ReplaceLast(string message, string colorHexOrName = "White")
        => Out.ReplaceLast(message, colorHexOrName);
    
    /// <summary>position 위치의 로그를 교체합니다. (0은 마지막 줄, 이전 줄은 -1, -2...)</summary>
    public static void Replace(string message, int position = 0, string colorHexOrName = "White")
        => Out.Replace(message, position, colorHexOrName);
    
    /// <summary>가장 마지막 줄에 고정되는 로그 핀을 생성합니다.</summary>
    public static LogPin? Pin(string message, string colorHexOrName = "White", bool hideTrace = true,
        [CallerFilePath] string filePath = "", [CallerMemberName] string memberName = "")
    {
        string formatted = FormatMessage(message, hideTrace, filePath, memberName);
        return Out.Pin(formatted, colorHexOrName);
    }
        
    /// <summary>활성화된 로그 핀을 강제 해제합니다.</summary>
    public static void UnPin() => Out.UnPin();

    private static void StoreMessage(string message)
    {
        if (_logQueue.Count >= MAX_COUNT)
        {
            _logQueue.TryDequeue(out _);
        }
        _logQueue.Enqueue(message);
    }
    
    /// <summary>작업을 실행하고 마지막 로그의 꼬리에 진행 중 효과를 비동기적으로 실행합니다.</summary>
    /// <param name="work">효과를 나타낼 작업입니다.</param>
    /// <param name="dotLength">따라붙는 점의 최대 개수입니다.</param>
    /// <param name="millisecondsInterval">점이 늘어나는 시간 간격입니다.</param>
    public static void RunWithPinnedCyclingDot(string message, Action work, int dotLength = 19, int millisecondsInterval = 30)
    {
        Volatile.Write(ref _lastRawMessage, message);
        StoreMessage(message);

        if (dotLength <= 0)
        {
            using var simplePin = Out.Pin(message);
            if (simplePin == null) Out.Append(message);
            work();
            return;
        }

        using var pin = Out.Pin($"{message}.");
        // 이미 다른 핀이 점유 중이면 일반 로그로 남기고 작업만 실행
        if (pin == null)
        {
            Out.Append(message);
            work();
            return;
        }

        using var cts = new CancellationTokenSource();
        var progressTask = Task.Run(async () =>
        {
            int i = 1;
            while (!cts.Token.IsCancellationRequested)
            {
                try
                {
                    await Task.Delay(millisecondsInterval, cts.Token);
                }
                catch (OperationCanceledException)
                {
                    break;
                }

                if (cts.Token.IsCancellationRequested) break;
                
                string dots = new string('.', (i % dotLength) + 1);
                pin.Message = $"{message}{dots}";
                i++;
            }
        });

        try
        {
            work();
        }
        finally
        {
            cts.Cancel();
            try { progressTask.Wait(); } catch (AggregateException) { }

            // Dispose 시 최종 확정될 텍스트에서 점을 제거
            pin.Message = message;
        }
    }
    
    /// <summary>UI 출력기가 연결되기 전에 콘솔로 로그를 전달하는 기본 프린터입니다.</summary>
    private sealed class ConsoleLogPrinter : ILogPrinter
    {
        public string DefaultColor => "White";

        public void Clear() { }
        public void Remove(int position = 0) { }
        public void Append(string message, string color = "White") => Console.WriteLine(message);
        public void Insert(string message, int position = 0, string color = "White") => Console.WriteLine(message);
        public void ReplaceLast(string message, string color = "White") => Console.WriteLine(message);
        public void Replace(string message, int position = 0, string color = "White") => Console.WriteLine(message);

        public LogPin? Pin(string message, string color = "White") => new LogPin(this, message, color);
        public void NotifyPinUpdated(LogPin pin) { }
        public void UnPin() { }
        public void UnPin(LogPin pin) => Console.WriteLine(pin.Message);
    }
}

