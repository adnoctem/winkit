using System;
using System.IO;
using System.Net;
using System.Net.Sockets;
using System.Threading.Tasks;

// One local conversation. Never relay or store a message.
public sealed class TestSmtpRelay : IDisposable
{
    readonly TcpListener listener = new TcpListener(IPAddress.Loopback, 0);
    readonly Task worker;
    public int Port { get; private set; }
    public bool DropReply;
    public volatile int Recipients;
    public volatile int Messages;

    public TestSmtpRelay(int accept)
    {
        listener.Start();
        Port = ((IPEndPoint)listener.LocalEndpoint).Port;
        worker = Task.Run(() => Serve(accept));
    }

    void Serve(int accept)
    {
        using (var socket = listener.AcceptTcpClient())
        using (var stream = socket.GetStream())
        using (var reader = new StreamReader(stream))
        using (var writer = new StreamWriter(stream) { AutoFlush = true, NewLine = "\r\n" })
        {
            stream.ReadTimeout = 7000;
            writer.WriteLine("220 localhost");
            string line;
            while ((line = reader.ReadLine()) != null)
            {
                switch (line.Split(' ')[0].ToUpperInvariant())
                {
                    case "EHLO":
                    case "HELO":
                    case "MAIL":
                        writer.WriteLine("250 localhost");
                        break;
                    case "RCPT":
                        writer.WriteLine(++Recipients <= accept ? "250 OK" : "550 hidden@example.invalid refused");
                        break;
                    case "DATA":
                        writer.WriteLine("354 send message");
                        while ((line = reader.ReadLine()) != ".")
                            if (line == null) return;
                        Messages++;
                        if (DropReply) return;
                        writer.WriteLine("250 OK");
                        break;
                    case "QUIT":
                        writer.WriteLine("221 bye");
                        return;
                    default:
                        writer.WriteLine("500 unsupported");
                        break;
                }
            }
        }
    }

    public void Dispose()
    {
        listener.Stop();
        if (!worker.Wait(8000)) throw new TimeoutException("Test relay did not finish.");
    }
}
