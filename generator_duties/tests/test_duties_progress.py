import io

from utils.progress import Progress, format_duration


class _Clock:
    def __init__(self):
        self.now = 100.0

    def __call__(self):
        return self.now


def _last_line(stream):
    return stream.getvalue().split("\r")[-1].rstrip()


def test_format_duration():
    assert format_duration(0) == "0:00"
    assert format_duration(65.4) == "1:05"
    assert format_duration(-3) == "0:00"


def test_progress_shows_share_stage_elapsed_and_remaining():
    clock, stream = _Clock(), io.StringIO()
    with Progress(100, stream=stream, clock=clock, interval=None) as progress:
        assert "ще: рахую…" in _last_line(stream)
        clock.now += 10
        progress.update("Функціональні: складаю книгу", 25)
        line = _last_line(stream)
        # Чверть за 10 с → усе за ~40 с → лишилось ~30 с.
        assert "25%" in line and "минуло 0:10 · ще ~0:30" in line
        assert line.endswith("Функціональні: складаю книгу")
        clock.now += 5  # довгий крок Word: поступу немає, а час іде
        assert progress.remaining() == 25
        progress.update("Посадові: готово", 20)  # назад не йде
        assert progress.done == 25
    final = stream.getvalue()
    assert final.endswith("\n") and "100%" in _last_line(stream) and "готово за 0:15" in _last_line(stream)


def test_progress_reports_stop_on_error():
    clock, stream = _Clock(), io.StringIO()
    try:
        with Progress(10, stream=stream, clock=clock, interval=None) as progress:
            progress.update("крок", 4)
            raise RuntimeError("збій")
    except RuntimeError:
        pass
    assert "зупинено" in _last_line(stream) and "40%" in _last_line(stream)


def test_progress_ticker_redraws_while_waiting():
    stream = io.StringIO()
    with Progress(10, stream=stream, interval=0.01) as progress:
        progress.update("чекаю на Word", 1)
        before = stream.getvalue().count("\r")
        import time
        time.sleep(0.1)
        assert stream.getvalue().count("\r") > before
