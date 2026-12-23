using System;
using System.IO.Ports;
using System.Net;
using System.Net.Sockets;
using System.ServiceProcess;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Timers;

namespace TCPIPConnector
{
    public partial class TCPSerialService : ServiceBase
    {
        private System.Timers.Timer timer1;
        private TcpListener listener;
        private SerialPort serialPort;
        private CancellationTokenSource cts;

        public TCPSerialService()
        {
            InitializeComponent();
        }

        protected override void OnStart(string[] args)
        {
            try
            {
                cts = new CancellationTokenSource();

                // Initialize and open serial port
                serialPort = new SerialPort("COM3", 9600, Parity.None, 8, StopBits.One)
                {
                    DtrEnable = true,
                    RtsEnable = true,
                    Handshake = Handshake.None,
                    ReadTimeout = 10000
                };
                serialPort.Open();

                // Start TCP listener
                listener = new TcpListener(IPAddress.Parse("192.168.100.102"), 2024);
                listener.Start();

                // Start accepting clients asynchronously
                Task.Run(() => AcceptClientsAsync(cts.Token), cts.Token);

                // Start timer for serial port polling
                timer1 = new System.Timers.Timer(100);
                timer1.Elapsed += Timer1_Elapsed;
                timer1.Start();

                TCPSettings.WriteErrorLog("Service started");
            }
            catch (Exception ex)
            {
                TCPSettings.WriteErrorLog(ex.Message);
            }
        }

        protected override void OnStop()
        {
            try
            {
                cts?.Cancel();
                timer1?.Stop();
                listener?.Stop();
                if (serialPort != null && serialPort.IsOpen)
                    serialPort.Close();
                TCPSettings.WriteErrorLog("Service stopped");
            }
            catch (Exception ex)
            {
                TCPSettings.WriteErrorLog(ex.Message);
            }
        }

        private void Timer1_Elapsed(object sender, ElapsedEventArgs e)
        {
            try
            {
                if (serialPort != null && serialPort.IsOpen)
                {
                    string message = serialPort.ReadExisting();
                    if (!string.IsNullOrEmpty(message))
                    {
                        TCPSettings.WriteErrorLog("Serial received: " + message);
                        // Optionally send to all connected clients
                        // This example does not keep a list of clients
                    }
                }
            }
            catch (Exception ex)
            {
                TCPSettings.WriteErrorLog("Serial read error: " + ex.Message);
            }
        }

        private async Task AcceptClientsAsync(CancellationToken token)
        {
            while (!token.IsCancellationRequested)
            {
                try
                {
                    var client = await listener.AcceptTcpClientAsync();
                    _ = Task.Run(() => HandleClientAsync(client, token), token);
                }
                catch (ObjectDisposedException)
                {
                    // Listener stopped
                    break;
                }
                catch (Exception ex)
                {
                    TCPSettings.WriteErrorLog("Accept client error: " + ex.Message);
                }
            }
        }

        private async Task HandleClientAsync(TcpClient client, CancellationToken token)
        {
            using (client)
            {
                try
                {
                    var stream = client.GetStream();
                    var buffer = new byte[1024];
                    int bytesRead;
                    while ((bytesRead = await stream.ReadAsync(buffer, 0, buffer.Length, token)) > 0)
                    {
                        string message = Encoding.ASCII.GetString(buffer, 0, bytesRead);
                        TCPSettings.WriteErrorLog("TCP received: " + message);
                        SendToSerial(message);
                    }
                }
                catch (Exception ex)
                {
                    TCPSettings.WriteErrorLog("Client handler error: " + ex.Message);
                }
            }
        }

        private void SendToSerial(string message)
        {
            try
            {
                if (serialPort != null && serialPort.IsOpen && !string.IsNullOrEmpty(message))
                {
                    serialPort.Write($"{(char)2}{message}{(char)3}");
                }
            }
            catch (Exception ex)
            {
                TCPSettings.WriteErrorLog("Serial write error: " + ex.Message);
            }
        }

        // Optionally, implement a method to send data back to TCP clients if needed
    }
}



//using System;
//using System.Collections.Generic;
//using System.ComponentModel;
//using System.Data;
//using System.Diagnostics;
//using System.IO;
//using System.IO.Ports;
//using System.Linq;
//using System.Net;
//using System.Net.Sockets;
//using System.ServiceProcess;
//using System.Text;
//using System.Threading.Tasks;
//using System.Timers;

//namespace TCPIPConnector
//{
//    public partial class TCPSerialService : ServiceBase
//    {
//        private Timer timer1 = null;
//        public static TcpClient client = new TcpClient();
//        public static TcpListener shut = new TcpListener(IPAddress.Parse("192.168.100.102") , 2024);
//        public static SerialPort SerialPort1 = new SerialPort();
//        string message;
//        public TCPSerialService()
//        {
//            InitializeComponent();
//            OpenSerialPort();

//        }

//        protected override void OnStart(string[] args)
//        {
//            try
//            {
//                timer1 = new Timer();
//                this.timer1.Interval = 100;
//                this.timer1.Elapsed += new System.Timers.ElapsedEventHandler(this.timer1_Tick);
//                timer1.Enabled = true;
//                timer1.Start();
//                TCPSettings.WriteErrorLog("Test window service started");
//                shut.Start();
//            }
//            catch (Exception ex)
//            {
//                TCPSettings.WriteErrorLog(ex.Message);
//            }

//        }

//        protected override void OnStop()
//        {
//            timer1.Enabled = false;
//            TCPSettings.WriteErrorLog("Test window service stopped");
//        }

//        private void timer1_Tick(object sender, ElapsedEventArgs e)
//        {
//            StartReceiving();
//            Read();
//        }
//        public void StartReceiving()
//        {
//            Byte[] bytes = new Byte[1024];
//            try
//            {
//                bool dataAvailable = false;
//                client = shut.AcceptTcpClient();
//                client.ReceiveBufferSize = 650000;
//                NetworkStream stream = client.GetStream();
//                int i;
//                while (true)
//                {
//                    if (!dataAvailable)
//                    {
//                        dataAvailable = stream.DataAvailable;
//                        if (shut.Pending())
//                        {
//                            TCPSettings.WriteErrorLog("found new client");
//                            break;
//                        }
//                    }
//                    if (dataAvailable)
//                    {
//                        i = stream.Read(bytes, 0, bytes.Length);
//                        message = Encoding.ASCII.GetString(bytes, 0, i);
//                        SendingToSerial(message);
//                        TCPSettings.WriteErrorLog(message);
//                        dataAvailable = false;
//                    }
//                    if (shut.Pending())
//                    {
//                        TCPSettings.WriteErrorLog("found new client");
//                        break;
//                    }
//                }
//            }
//            catch (Exception ex)
//            {
//                TCPSettings.WriteErrorLog(ex.ToString());
//            }
//        }

//        public static void StartSending(string message)
//        {
//            try
//            {
//                if (message.Contains((char)6) == false)
//                {
//                    byte[] data = Encoding.ASCII.GetBytes(message);
//                    client = shut.AcceptTcpClient();
//                    client.ReceiveBufferSize = 650000;
//                    using (NetworkStream stream = client.GetStream())
//                    {
//                        stream.Write(data, 0, data.Length);
//                    }
//                    TCPSettings.WriteErrorLog(message);
//                }
//                TCPSettings.WriteErrorLog(message);
//            }
//            catch (ArgumentNullException e)
//            {
//                TCPSettings.WriteErrorLog(e.Message + " ArgumentNullException");
//            }
//            catch (SocketException e)
//            {
//                TCPSettings.WriteErrorLog(e.Message + " SocketException");
//            }
//        }
//        //Function to send Data from LIS to Serial Commmunicator
//        public static void ReplyToSend(string message)
//        {
//            try
//            {
//                byte[] data = Encoding.ASCII.GetBytes(message);
//                client = shut.AcceptTcpClient();
//                client.ReceiveBufferSize = 650000;
//                using (NetworkStream stream = client.GetStream())
//                {
//                    stream.Write(data, 0, data.Length);
//                    stream.Flush();
//                }
//            }
//            catch (ArgumentNullException e)
//            {
//                TCPSettings.WriteErrorLog(e.Message + " ArgumentNullException");
//            }
//            catch (SocketException e)
//            {
//                TCPSettings.WriteErrorLog(e.Message + " SocketException");
//            }
//        }

//        //Function to Receive data from LIS
//        public static void Read()
//        {
//            try
//            {
//                if (SerialPort1.IsOpen)
//                {
//                    string message = SerialPort1.ReadExisting();
//                    if (message != "")
//                    {
//                        TCPSettings.WriteErrorLog(message);
//                        StartSending(message);
//                    }
//                }
//            }
//            catch (Exception ex)
//            {
//                TCPSettings.WriteErrorLog(ex.Message);
//            }
//        }
//        //Function to send data from Serial Communicator to LIS
//        public static void SendingToSerial(string message)
//        {
//            if (SerialPort1.IsOpen)
//            {
//                if (message != "")
//                {
//                    SerialPort1.Write((char)2 + message + (char)3);
//                }
//            }
//        }
//        public static void OpenSerialPort()
//        {
//            SerialPort1.PortName = "COM3";
//            SerialPort1.BaudRate = 9600;
//            SerialPort1.DataBits = 8;
//            SerialPort1.Parity = Parity.None;
//            SerialPort1.StopBits = StopBits.One;
//            SerialPort1.DtrEnable = true;
//            SerialPort1.RtsEnable = true; 
//            SerialPort1.Handshake = Handshake.None;
//            SerialPort1.ReadTimeout = 10000;
//            SerialPort1.Open();
//        }
//        public string GetMCID(string mess)
//        {
//            string[] str;
//            string[] strTemp;
//            str = mess.Split((char)13);
//            strTemp = str[0].Split((char)124);
//            return strTemp[9];
//        }
//    }
//}
