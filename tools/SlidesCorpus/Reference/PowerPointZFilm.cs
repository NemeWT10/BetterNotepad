namespace SlidesCorpus
{
    // Lets PowerPoint make a film of a presentation, with the times the file says: the only way to see what it draws between the beginning and
    // the end of a transition or an animation.
    public sealed partial class PowerPoint
    {
        // PowerPoint works on the film in the background. 24 s of show take a minute or two; more than this is not waited for.
        const int FilmSeconds = 240;

        [MethodImpl(MethodImplOptions.NoInlining)]
        void WriteFilm(dynamic app, string file, string target)
        {
            Directory.CreateDirectory(target);
            var film = Path.Combine(target, Path.GetFileNameWithoutExtension(file) + ".mp4");
            if (File.Exists(film)) File.Delete(film);
            var clock = Stopwatch.StartNew();
            // Read-only, with its own name, without a window.
            dynamic deck = app.Presentations.Open(file, -1, 0, 0);
            var status = 0;
            var others = false;
            try
            {
                // Times of the file, 5 s for slides without one (there is none), 720 lines, 30 pictures per second, best quality.
                deck.CreateVideo(film, -1, 5, 720, 30, 100);
                do
                {
                    Thread.Sleep(500);
                    if (_late) return;
                    // 0 none, 1 in progress, 2 queued, 3 done, 4 failed
                    status = (int)deck.CreateVideoStatus;
                    // Somebody opened a file of their own meanwhile. They get messages again at once. The film goes on to its end: closing a
                    // presentation in the middle of it could put a question on their screen. After it the program is theirs, as always.
                    if (!others && Foreign(app)) { others = true; app.DisplayAlerts = 2; }
                }
                while ((status == 1 || status == 2) && clock.Elapsed.TotalSeconds < FilmSeconds);
                if (status != 3) throw new InvalidOperationException(status == 4 ? "PowerPoint could not make the film." : status == 0 ? "PowerPoint did not begin with the film." : "The film was not ready after " + FilmSeconds + " s.");
                Console.WriteLine(Path.GetFileName(film) + ": " + new FileInfo(film).Length / 1024 + " KB, " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s");
            }
            finally
            {
                if (!_late) { deck.Saved = -1; deck.Close(); }
                // Half a film would only be taken for a whole one.
                if (status != 3) try { File.Delete(film); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }
    }
}
