using System;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;

// Used only in the dedicated Windows PowerShell lab worker.
public sealed class LabSubmission
{
    readonly string pin;

    public LabSubmission(string sha256)
    {
        pin = sha256;
    }

    public bool Validate(object sender, X509Certificate certificate, X509Chain chain, SslPolicyErrors errors)
    {
        if (certificate == null) return false;
        if (String.IsNullOrEmpty(pin)) return errors == SslPolicyErrors.None;

        // A pin can replace trust in the issuer of one self-signed lab leaf only.
        // Leave name, lifetime, usage and all other chain checks intact.
        if (errors != SslPolicyErrors.None)
        {
            if (errors != SslPolicyErrors.RemoteCertificateChainErrors || chain == null ||
                chain.ChainElements.Count != 1 || chain.ChainStatus.Length != 1 ||
                chain.ChainStatus[0].Status != X509ChainStatusFlags.UntrustedRoot ||
                certificate.Issuer != certificate.Subject) return false;
        }
        using (var leaf = new X509Certificate2(certificate))
        using (var hash = SHA256.Create())
        {
            if (DateTime.Now < leaf.NotBefore || DateTime.Now > leaf.NotAfter) return false;
            var digest = BitConverter.ToString(hash.ComputeHash(leaf.RawData)).Replace("-", "");
            return String.Equals(pin, digest, StringComparison.OrdinalIgnoreCase);
        }
    }

    public RemoteCertificateValidationCallback Validator
    {
        get { return Validate; }
    }

    static string ReadReply(StreamReader reader, string code)
    {
        var reply = new StringBuilder();
        for (int i = 0; i < 64; ++i)
        {
            var line = reader.ReadLine();
            if (line == null || line.Length < 4 || !line.StartsWith(code, StringComparison.Ordinal))
                throw new IOException("Expected SMTP " + code + ", received " +
                    (line != null && line.Length >= 3 ? line.Substring(0, 3) : "no response"));
            reply.AppendLine(line);
            if (line[3] == ' ') return reply.ToString();
            if (line[3] != '-') break;
        }
        throw new IOException("Malformed or excessive SMTP response.");
    }

    static string Hello(StreamReader reader, StreamWriter writer)
    {
        writer.WriteLine("EHLO " + Environment.MachineName);
        return ReadReply(reader, "250");
    }

    // Negative control. No AUTH, RCPT or DATA is ever issued on this connection.
    public string CheckAnonymous(string server, string address)
    {
        if (address.IndexOfAny(new[] { '\r', '\n', '<', '>' }) >= 0)
            throw new ArgumentException("Expected a single synthetic address.");
        using (var client = new TcpClient())
        {
            if (!client.ConnectAsync(server, 587).Wait(10000)) throw new TimeoutException("SMTP connect timeout.");
            client.ReceiveTimeout = 30000;
            client.SendTimeout = 30000;
            using (var stream = client.GetStream())
            using (var reader = new StreamReader(stream, Encoding.ASCII))
            using (var writer = new StreamWriter(stream, Encoding.ASCII) { AutoFlush = true, NewLine = "\r\n" })
            {
                ReadReply(reader, "220");
                if (Hello(reader, writer).IndexOf("STARTTLS", StringComparison.OrdinalIgnoreCase) < 0)
                    throw new IOException("STARTTLS unavailable.");
                writer.WriteLine("STARTTLS");
                ReadReply(reader, "220");
                using (var tls = new SslStream(stream, true, Validate))
                {
                    tls.AuthenticateAsClient(server, null, System.Security.Authentication.SslProtocols.Tls12, false);
                    using (var secureReader = new StreamReader(tls, Encoding.ASCII, false, 1024, true))
                    using (var secureWriter = new StreamWriter(tls, Encoding.ASCII, 1024, true) { AutoFlush = true, NewLine = "\r\n" })
                    {
                        if (Hello(secureReader, secureWriter).IndexOf("AUTH ", StringComparison.OrdinalIgnoreCase) < 0)
                            throw new IOException("AUTH unavailable after STARTTLS.");
                        secureWriter.WriteLine("MAIL FROM:<" + address + ">");
                        var denial = ReadReply(secureReader, "530");
                        if (!denial.StartsWith("530 5.7.", StringComparison.Ordinal))
                            throw new IOException("Expected an authentication requirement.");
                        secureWriter.WriteLine("QUIT");
                        return tls.SslProtocol.ToString();
                    }
                }
            }
        }
    }
}
