using MailKit.Net.Smtp;
using MailKit.Security;
using MimeKit;

namespace API_INDER_INFORMES.Services;

public class EmailService
{
    private readonly IConfiguration _configuration;
    private readonly string _smtpServer;
    private readonly int _smtpPort;
    private readonly string _smtpUsername;
    private readonly string _smtpPassword;
    private readonly string _fromEmail;
    private readonly string _fromName;
    private readonly string _defaultRecipient;

    public EmailService(IConfiguration configuration)
    {
        _configuration = configuration;
        _smtpServer = _configuration["EmailSettings:SmtpServer"] ?? "mail.1cero1.com";
        _smtpPort = int.Parse(_configuration["EmailSettings:SmtpPort"] ?? "465");
        _smtpUsername = _configuration["EmailSettings:Username"] ?? "";
        _smtpPassword = _configuration["EmailSettings:Password"] ?? "";
        _fromEmail = _configuration["EmailSettings:FromEmail"] ?? "";
        _fromName = _configuration["EmailSettings:FromName"] ?? "API INDER Informes";
        _defaultRecipient = _configuration["EmailSettings:DefaultRecipient"] ?? "jdavidruiz333@gmail.com";
    }

    public async Task SendEmailAsync(string toEmail, string subject, string body, string fileName, byte[] attachmentPath = null)
    {
        try
        {

            if (string.IsNullOrEmpty(toEmail))
            {
                toEmail = _defaultRecipient;
            }


            var email = new MimeMessage();
            email.From.Add(new MailboxAddress(_fromName, _fromEmail));
            email.To.Add(new MailboxAddress("Destinatario", toEmail));
            email.Subject = subject;


            var builder = new BodyBuilder
            {
                HtmlBody = body
            };


            if (attachmentPath != null && attachmentPath.Length > 0)
            {
                builder.Attachments.Add(fileName, attachmentPath);
            }

            email.Body = builder.ToMessageBody();


            using (var smtp = new SmtpClient())
            {

                smtp.Timeout = 15000;


                smtp.ServerCertificateValidationCallback = (s, c, h, e) => true;



                try
                {

                    if (_smtpPort == 465)
                    {
                        await smtp.ConnectAsync(_smtpServer, _smtpPort, SecureSocketOptions.SslOnConnect);
                    }
                    else
                    {
                        await smtp.ConnectAsync(_smtpServer, _smtpPort, SecureSocketOptions.StartTls);
                    }
                }
                catch (Exception ex)
                {
                    try
                    {

                        await smtp.ConnectAsync(_smtpServer, _smtpPort, SecureSocketOptions.Auto);
                    }
                    catch (Exception ex2)
                    {
                        await smtp.ConnectAsync(_smtpServer, _smtpPort, SecureSocketOptions.None);
                    }
                }


                await smtp.AuthenticateAsync(_smtpUsername, _smtpPassword);


                await smtp.SendAsync(email);


                await smtp.DisconnectAsync(true);
            }
        }
        catch (Exception ex)
        {
            throw new Exception($"Error al enviar el correo: {ex.Message}", ex);
        }
    }
}