using Avalonia.Controls;
using Avalonia.Controls.Documents;
using Avalonia.Media;
using Avalonia.Threading;
using RimExtractorCore;

namespace RimExtractorFace.Utils;

/// <summary>로그창 출력기 클래스입니다. Core의 Log 클래스에 등록해서 사용합니다.</summary>
public class LogPrinter : ILogPrinter, IDisposable
{
    private const int MaxLineCount = 10000;

    private readonly SelectableTextBlock _textBlock;
    private readonly ScrollViewer _scrollViewer;
    private readonly StreamWriter _logFileWriter;
    private readonly object _lock = new();

    private LogPin? _currentPin;
    private LogPin? _pendingPinUpdate;
    private Run? _currentPinRun;

    public LogPin? CurrentPin
    {
        get { lock (_lock) return _currentPin; }
    }

    public string DefaultColor => "White";
    
    public LogPrinter(SelectableTextBlock textBlock, ScrollViewer scrollViewer)
    {
        _textBlock = textBlock;
        _scrollViewer = scrollViewer;
        _logFileWriter = File.CreateText("log.txt");
    }
    
    public void Clear()
    {
        Dispatcher.UIThread.Post(() =>
        {
            _textBlock.Inlines!.Clear();

            if (_currentPinRun != null)
            {
                _textBlock.Inlines.Add(_currentPinRun);
            }
        });
    }

    public void Remove(int position = 0)
    {
        if (position > 0) return;

        Dispatcher.UIThread.Post(() =>
        {
            int normalCount = GetNormalLineCount();
            int targetIndex = normalCount - 1 + position;
            if (targetIndex >= 0 && targetIndex < normalCount)
            {
                _textBlock.Inlines!.RemoveAt(targetIndex);
            }
        });
    }

    public void Append(string message, string color = "White")
    {
        Insert(message, 0, color);
    }

    public void Insert(string message, int position = 0, string color = "White")
    {
        lock (_lock)
        {
            _logFileWriter.WriteLine(message);
            _logFileWriter.Flush();
        }

        Dispatcher.UIThread.Post(() =>
        {
            TrimOverflowLines();

            int normalCount = GetNormalLineCount();
            int targetIndex = Math.Clamp(normalCount + position, 0, normalCount);
            var run = CreateRun(message, color);

            _textBlock.Inlines!.Insert(targetIndex, run);

            if (position >= 0)
            {
                _scrollViewer.ScrollToEnd();
            }
        });
    }

    public void ReplaceLast(string message, string color = "White")
    {
        Replace(message, 0, color);
    }

    public void Replace(string message, int position = 0, string color = "White")
    {
        if (position > 0) return;

        Dispatcher.UIThread.Post(() =>
        {
            int normalCount = GetNormalLineCount();
            int targetIndex = normalCount - 1 + position;
            if (targetIndex >= 0 && targetIndex < normalCount)
            {
                _textBlock.Inlines![targetIndex] = CreateRun(message, color);
            }
        });
    }

    public LogPin? Pin(string message, string color = "White")
    {
        LogPin newPin;

        lock (_lock)
        {
            if (_currentPin != null)
                return null;

            newPin = new LogPin(this, message, color);
            _currentPin = newPin;
            _pendingPinUpdate = null;
        }

        Dispatcher.UIThread.Post(() =>
        {
            lock (_lock)
            {
                if (_currentPin != newPin) return;
            }

            TrimOverflowLines();
            var run = CreateRun(newPin.Message, newPin.Color);
            _currentPinRun = run;
            _textBlock.Inlines!.Add(run);
            _scrollViewer.ScrollToEnd();
        });

        return newPin;
    }

    /// <summary>등록된 핀을 강제 해제합니다.</summary>
    public void UnPin()
    {
        LogPin? targetPin;
        lock (_lock)
        {
            targetPin = _currentPin;
            _currentPin = null;
            _pendingPinUpdate = null;
        }

        if (targetPin != null)
        {
            FinalizePinOnLogAndUi(targetPin);
        }
    }

    /// <summary>특정 핀을 해제합니다.</summary>
    public void UnPin(LogPin pin)
    {
        bool shouldFinalize = false;
        lock (_lock)
        {
            if (_currentPin == pin)
            {
                _currentPin = null;
                _pendingPinUpdate = null;
                shouldFinalize = true;
            }
        }

        if (shouldFinalize)
        {
            FinalizePinOnLogAndUi(pin);
        }
    }

    public void NotifyPinUpdated(LogPin pin)
    {
        lock (_lock)
        {
            if (_currentPin != pin) return;

            bool shouldPost = _pendingPinUpdate == null;
            _pendingPinUpdate = pin;

            if (shouldPost)
            {
                Dispatcher.UIThread.Post(FlushPendingPinUpdate, DispatcherPriority.Background);
            }
        }
    }

    private void FlushPendingPinUpdate()
    {
        LogPin? pin;
        string message;
        string color;

        lock (_lock)
        {
            pin = _pendingPinUpdate;
            _pendingPinUpdate = null;

            if (pin == null || _currentPin != pin) return;
            message = pin.Message;
            color = pin.Color;
        }

        var inlines = _textBlock.Inlines!;
        var updatedRun = CreateRun(message, color);

        if (_currentPinRun != null)
        {
            int idx = inlines.IndexOf(_currentPinRun);
            if (idx >= 0)
            {
                if (idx == inlines.Count - 1)
                {
                    inlines[idx] = updatedRun;
                }
                else
                {
                    inlines.RemoveAt(idx);
                    inlines.Add(updatedRun);
                }
                _currentPinRun = updatedRun;
                return;
            }
        }

        inlines.Add(updatedRun);
        _currentPinRun = updatedRun;
    }

    /// <summary>핀의 동작을 중단시키고 일반 로그로 전환합니다.</summary>
    private void FinalizePinOnLogAndUi(LogPin pin)
    {
        string finalMessage = pin.Message;
        string finalColor = pin.Color;

        lock (_lock)
        {
            _logFileWriter.WriteLine(finalMessage);
            _logFileWriter.Flush();
        }

        Dispatcher.UIThread.Post(() =>
        {
            var inlines = _textBlock.Inlines!;
            var finalRun = CreateRun(finalMessage, finalColor);

            if (_currentPinRun != null)
            {
                int idx = inlines.IndexOf(_currentPinRun);
                if (idx >= 0)
                {
                    inlines[idx] = finalRun;
                }
                else
                {
                    inlines.Add(finalRun);
                }
                _currentPinRun = null;
            }
            else
            {
                inlines.Add(finalRun);
            }

            _scrollViewer.ScrollToEnd();
        });
    }

    /// <summary>활성 핀을 제외한 일반 로그 줄 수를 반환합니다.</summary>
    private int GetNormalLineCount()
    {
        var inlines = _textBlock.Inlines!;
        if (_currentPinRun != null && inlines.Count > 0 && inlines[^1] == _currentPinRun)
        {
            return inlines.Count - 1;
        }
        return inlines.Count;
    }

    /// <summary>출력줄 개수가 설정값을 넘어서면 가장 오래된 것 부터 지웁니다.</summary>
    private void TrimOverflowLines()
    {
        var inlines = _textBlock.Inlines!;
        
        while (inlines.Count > MaxLineCount)
            inlines.RemoveAt(0);
    }

    private Run CreateRun(string message, string color)
    {
        IBrush foreground = Brushes.White;
        if (!string.IsNullOrWhiteSpace(color) && !color.Equals(DefaultColor, StringComparison.OrdinalIgnoreCase))
        {
            try { foreground = Brush.Parse(color); } catch { }
        }

        return new Run
        {
            Text = message + Environment.NewLine,
            Foreground = foreground
        };
    }
    
    public void Dispose()
    {
        lock (_lock)
        {
            _logFileWriter.Flush();
            _logFileWriter.Close();
            _logFileWriter.Dispose();
        }
    }
}