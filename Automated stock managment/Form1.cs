using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace Automated_stock_managment
{
    public partial class PPG_nov : Form
    {
        public static string Januari; //{ get; set; }
        public static string Fevruari; //{ get; set; }
        public static string Mart; //{ get; set; }
        public static string April; //{ get; set; }
        public static string Maj; //{ get; set; }
        public static string Juni; //{ get; set; }
        public static string Juli; //{ get; set; }
        public static string Avgust; // { get; set; }
        public static string Septemvri; //{ get; set; }
        public static string Oktomvri; //{ get; set; }
        public static string Noemvri; //{ get; set; } 
        public static string Dekemvri; //{ get; set; }

        public static double HDG_januari_proc;
        public static double PPG_januari_proc;
        public static double HDG_fevruari_proc;
        public static double PPG_fevruari_proc;
        public static double PPG_mart_proc;
        public static double HDG_mart_proc;
        public static double HDG_april_proc;
        public static double PPG_april_proc;
        public static double HDG_maj_proc;
        public static double PPG_maj_proc;
        public static double HDG_juni_proc;
        public static double PPG_juni_proc;
        public static double HDG_juli_proc;
        public static double PPG_juli_proc;
        public static double HDG_avgust_proc;
        public static double PPG_avgust_proc;
        public static double HDG_septemvri_proc;
        public static double PPG_septemvri_proc;
        public static double HDG_oktomvri_proc;
        public static double PPG_oktomvri_proc;
        public static double HDG_dekemvri_proc;
        public static double PPG_dekemvri_proc;
        public static double HDG_noemvri_proc;
        public static double PPG_noemvri_proc;

        public static int pochetok_jan;
        public static int pochetok_fev;
        public static int pochetok_mart;
        public static int pochetok_april;
        public static int pochetok_maj;
        public static int pochetok_juni;
        public static int pochetok_juli;
        public static int pochetok_avg;
        public static int pochetok_sep;
        public static int pochetok_okt;
        public static int pochetok_noem;
        public static int pochetok_dek;


        public PPG_nov()
        {
            InitializeComponent();
            InitializeMyComponents();
        }
        private void InitializeMyComponents()
        {
            this.januari.Text = "13300";
            this.fevruari.Text = "13300";
            this.mart.Text = "13300";
            this.april.Text = "13300";
            this.maj.Text = "13300";
            this.juni.Text = "13300";
            this.juli.Text = "13300";
            this.avgust.Text = "13300";
            this.septemvri.Text = "13300";
            this.oktomvri.Text = "13300";
            this.noemvri.Text = "13300";
            this.dekemvri.Text = "13300";
            this.PPG_jan.Text = "6305";
            this.HDG_jan.Text = "6995";
            this.PPG_fev.Text = "6305";
            this.HDG_fev.Text = "6995";
            this.mart_PPG.Text = "6305";
            this.mart_HDG.Text = "6995";
            this.april_PPG.Text = "6305";
            this.april_HDG.Text = "6995";
            this.maj_PPG.Text = "6305";
            this.maj_HDG.Text = "6995";
            this.juni_HDG.Text = "6995";
            this.juni_PPG.Text = "6305";
            this.juli_HDG.Text = "6995";
            this.juli_PPG.Text = "6305";
            this.PPG_avg.Text = "6305";
            this.HDG_avg.Text = "6995";
            this.PPG_sept.Text = "6305";
            this.HDG_sept.Text = "6995";
            this.PPG_okt.Text = "6305";
            this.HDG_okt.Text = "6995";
            this.PPG_noem.Text = "6305";
            this.HDG_noem.Text = "6995";
            this.PPG_dek.Text = "6305";
            this.HDG_dek.Text = "6995";
            this.den_jan.Text = "1";
            this.den_fev.Text = "1";
            this.den_mart.Text = "1";
            this.den_april.Text = "1";
            this.den_maj.Text = "1";
            this.den_juni.Text = "1";
            this.den_juli.Text = "1";
            this.den_avgust.Text = "1";
            this.den_sept.Text = "1";
            this.den_okt.Text = "1";
            this.den_noem.Text = "1";
            this.den_dek.Text = "1";

        }
        private void label2_Click(object sender, EventArgs e)
        {

        }

        private void januari_TextChanged(object sender, EventArgs e)
        {
            Januari = januari.Text;
        }

        private void fevruari_TextChanged(object sender, EventArgs e)
        {
            Fevruari = fevruari.Text;
        }

        private void mart_TextChanged(object sender, EventArgs e)
        {
            Mart = mart.Text;
        }

        private void april_TextChanged(object sender, EventArgs e)
        {
            April = april.Text;
        }

        private void maj_TextChanged(object sender, EventArgs e)
        {
            Maj = maj.Text;
        }

        private void juni_TextChanged(object sender, EventArgs e)
        {
            Juni = juni.Text;
        }

        private void juli_TextChanged(object sender, EventArgs e)
        {
            Juli = juli.Text;
        }

        private void avgust_TextChanged(object sender, EventArgs e)
        {
            Avgust = avgust.Text;
        }

        private void septemvri_TextChanged(object sender, EventArgs e)
        {
            Septemvri = septemvri.Text;
        }

        private void oktomvri_TextChanged(object sender, EventArgs e)
        {
            Oktomvri = oktomvri.Text;
        }

        private void noemvri_TextChanged(object sender, EventArgs e)
        {
            Noemvri = noemvri.Text;
        }

        private void dekemvri_TextChanged(object sender, EventArgs e)
        {
            Dekemvri = dekemvri.Text;
        }

        private void button1_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {
            
        }

        private void HDG_mart_TextChanged(object sender, EventArgs e)
        {

        }

        private bool _isUpdating = false;

        private void PPG_jan_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_januari = PPG_jan.Text;
                    string vlez_jan = januari.Text;

                    if (int.TryParse(PPG_januari, out int PPG_januariValue) && int.TryParse(vlez_jan, out int vlez_janValue))
                    {
                        int HDG_jan_Value = vlez_janValue - PPG_januariValue;
                        this.HDG_jan.Text = HDG_jan_Value.ToString();
                        HDG_januari_proc = Convert.ToDouble(HDG_jan_Value) / Convert.ToDouble(vlez_janValue) * 100;
                        PPG_januari_proc = Convert.ToDouble(PPG_januariValue) / Convert.ToDouble(vlez_janValue) * 100;

                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.HDG_jan.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void HDG_jan_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_januari = HDG_jan.Text;
                string vlez_jan = januari.Text;

                if (int.TryParse(HDG_januari, out int HDG_januariValue) && int.TryParse(vlez_jan, out int vlez_janValue))
                {
                    int PPG_jan_Value = vlez_janValue - HDG_januariValue;
                    this.PPG_jan.Text = PPG_jan_Value.ToString();
                    PPG_januari_proc = Convert.ToDouble(PPG_jan_Value)/ Convert.ToDouble(vlez_janValue) * 100;
                    HDG_januari_proc = Convert.ToDouble(HDG_januariValue) / Convert.ToDouble(vlez_janValue) * 100;

                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_jan.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void HDG_fev_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_fevruari = HDG_fev.Text;
                string vlez_fev = fevruari.Text;

                if (int.TryParse(HDG_fevruari, out int HDG_fevruariValue) && int.TryParse(vlez_fev, out int vlez_fevValue))
                {
                    int PPG_fev_Value = vlez_fevValue - HDG_fevruariValue;
                    this.PPG_fev.Text = PPG_fev_Value.ToString();
                    PPG_fevruari_proc = Convert.ToDouble(PPG_fev_Value) / Convert.ToDouble(vlez_fevValue) * 100;
                    HDG_fevruari_proc = Convert.ToDouble(HDG_fevruariValue) / Convert.ToDouble(vlez_fevValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_fev.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void mart_HDG_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_mart = mart_HDG.Text;
                string vlez_mart = mart.Text;

                if (int.TryParse(HDG_mart, out int HDG_martValue) && int.TryParse(vlez_mart, out int vlez_martValue))
                {
                    int PPG_mart_Value = vlez_martValue - HDG_martValue;
                    this.mart_PPG.Text = PPG_mart_Value.ToString();
                    PPG_mart_proc = Convert.ToDouble(PPG_mart_Value) / Convert.ToDouble(vlez_martValue) * 100;
                    HDG_mart_proc = Convert.ToDouble(HDG_martValue) / Convert.ToDouble(vlez_martValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.mart_PPG.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void PPG_fev_TextChanged(object sender, EventArgs e)
        {
            {
                {
                    if (_isUpdating) return;

                    try
                    {
                        _isUpdating = true;

                        string PPG_fevruari = PPG_fev.Text;
                        string vlez_fev = fevruari.Text;

                        if (int.TryParse(PPG_fevruari, out int PPG_fevruariValue) && int.TryParse(vlez_fev, out int vlez_fevValue))
                        {
                            int HDG_fev_Value = vlez_fevValue - PPG_fevruariValue;
                            this.HDG_fev.Text = HDG_fev_Value.ToString();
                            HDG_fevruari_proc = Convert.ToDouble(HDG_fev_Value) / Convert.ToDouble(vlez_fevValue) * 100;
                            PPG_fevruari_proc = Convert.ToDouble(PPG_fevruariValue) / Convert.ToDouble(vlez_fevValue) * 100;

                        }
                        else
                        {
                            // ako se vnese nevaliden input
                            this.HDG_fev.Text = "0";
                        }
                    }
                    finally
                    {
                        _isUpdating = false;
                    }
                }
            }
        }

        private void mart_PPG_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_mart = mart_PPG.Text;
                    string vlez_mart = mart.Text;

                    if (int.TryParse(PPG_mart, out int PPG_martValue) && int.TryParse(vlez_mart, out int vlez_martValue))
                    {
                        int HDG_mart_Value = vlez_martValue - PPG_martValue;
                        this.mart_HDG.Text = HDG_mart_Value.ToString();
                        HDG_mart_proc = Convert.ToDouble(HDG_mart_Value) / Convert.ToDouble(vlez_martValue) * 100;
                        PPG_mart_proc = Convert.ToDouble(PPG_martValue) / Convert.ToDouble(vlez_martValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.mart_HDG.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void april_HDG_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_april = april_HDG.Text;
                string vlez_april = april.Text;

                if (int.TryParse(HDG_april, out int HDG_aprilValue) && int.TryParse(vlez_april, out int vlez_aprilValue))
                {
                    int PPG_april_Value = vlez_aprilValue - HDG_aprilValue;
                    this.april_PPG.Text = PPG_april_Value.ToString();
                    PPG_april_proc = Convert.ToDouble(PPG_april_Value) / Convert.ToDouble(vlez_aprilValue) * 100;
                    HDG_april_proc = Convert.ToDouble(HDG_aprilValue) / Convert.ToDouble(vlez_aprilValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.april_PPG.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void april_PPG_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_april = april_PPG.Text;
                    string vlez_april = april.Text;

                    if (int.TryParse(PPG_april, out int PPG_aprilValue) && int.TryParse(vlez_april, out int vlez_aprilValue))
                    {
                        int HDG_april_Value = vlez_aprilValue - PPG_aprilValue;
                        this.april_HDG.Text = HDG_april_Value.ToString();
                        HDG_april_proc = Convert.ToDouble(HDG_april_Value) / Convert.ToDouble(vlez_aprilValue) * 100;
                        PPG_april_proc = Convert.ToDouble(PPG_aprilValue) / Convert.ToDouble(vlez_aprilValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.april_HDG.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void maj_HDG_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_maj = maj_HDG.Text;
                string vlez_maj = maj.Text;

                if (int.TryParse(HDG_maj, out int HDG_majValue) && int.TryParse(vlez_maj, out int vlez_majValue))
                {
                    int PPG_maj_Value = vlez_majValue - HDG_majValue;
                    this.maj_PPG.Text = PPG_maj_Value.ToString();
                    PPG_maj_proc = Convert.ToDouble(PPG_maj_Value) / Convert.ToDouble(vlez_majValue) * 100;
                    HDG_maj_proc = Convert.ToDouble(HDG_majValue) / Convert.ToDouble(vlez_majValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.maj_PPG.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void maj_PPG_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_maj = maj_PPG.Text;
                    string vlez_maj = maj.Text;

                    if (int.TryParse(PPG_maj, out int PPG_majValue) && int.TryParse(vlez_maj, out int vlez_majValue))
                    {
                        int HDG_maj_Value = vlez_majValue - PPG_majValue;
                        this.maj_HDG.Text = HDG_maj_Value.ToString();
                        HDG_maj_proc = Convert.ToDouble(HDG_maj_Value) / Convert.ToDouble(vlez_majValue) * 100;
                        PPG_maj_proc = Convert.ToDouble(PPG_majValue) / Convert.ToDouble(vlez_majValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.maj_HDG.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void juni_HDG_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_juni = juni_HDG.Text;
                string vlez_juni = juni.Text;

                if (int.TryParse(HDG_juni, out int HDG_juniValue) && int.TryParse(vlez_juni, out int vlez_juniValue))
                {
                    int PPG_juni_Value = vlez_juniValue - HDG_juniValue;
                    this.juni_PPG.Text = PPG_juni_Value.ToString();
                    PPG_juni_proc = Convert.ToDouble(PPG_juni_Value) / Convert.ToDouble(vlez_juniValue) * 100;
                    HDG_juni_proc = Convert.ToDouble(HDG_juniValue) / Convert.ToDouble(vlez_juniValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.juni_PPG.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void juni_PPG_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_juni = juni_PPG.Text;
                    string vlez_juni = juni.Text;

                    if (int.TryParse(PPG_juni, out int PPG_juniValue) && int.TryParse(vlez_juni, out int vlez_juniValue))
                    {
                        int HDG_juni_Value = vlez_juniValue - PPG_juniValue;
                        this.juni_HDG.Text = HDG_juni_Value.ToString();
                        HDG_juni_proc = Convert.ToDouble(HDG_juni_Value) / Convert.ToDouble(vlez_juniValue) * 100;
                        PPG_juni_proc = Convert.ToDouble(PPG_juniValue) / Convert.ToDouble(vlez_juniValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.juni_HDG.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void juli_HDG_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_juli = juli_HDG.Text;
                string vlez_juli = juli.Text;

                if (int.TryParse(HDG_juli, out int HDG_juliValue) && int.TryParse(vlez_juli, out int vlez_juliValue))
                {
                    int PPG_juli_Value = vlez_juliValue - HDG_juliValue;
                    this.juli_PPG.Text = PPG_juli_Value.ToString();
                    PPG_juli_proc = Convert.ToDouble(PPG_juli_Value) / Convert.ToDouble(vlez_juliValue) * 100;
                    HDG_juli_proc = Convert.ToDouble(HDG_juliValue) / Convert.ToDouble(vlez_juliValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.juli_PPG.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void juli_PPG_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_juli = juli_PPG.Text;
                    string vlez_juli = juli.Text;

                    if (int.TryParse(PPG_juli, out int PPG_juliValue) && int.TryParse(vlez_juli, out int vlez_juliValue))
                    {
                        int HDG_juli_Value = vlez_juliValue - PPG_juliValue;
                        this.juli_HDG.Text = HDG_juli_Value.ToString();
                        HDG_juli_proc = Convert.ToDouble(HDG_juli_Value) / Convert.ToDouble(vlez_juliValue) * 100;
                        PPG_juli_proc = Convert.ToDouble(PPG_juliValue) / Convert.ToDouble(vlez_juliValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.juli_HDG.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void HDG_avg_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_avgust = HDG_avg.Text;
                string vlez_avgust = avgust.Text;

                if (int.TryParse(HDG_avgust, out int HDG_avgustValue) && int.TryParse(vlez_avgust, out int vlez_avgustValue))
                {
                    int PPG_avgust_Value = vlez_avgustValue - HDG_avgustValue;
                    this.PPG_avg.Text = PPG_avgust_Value.ToString();
                    PPG_avgust_proc = Convert.ToDouble(PPG_avgust_Value) / Convert.ToDouble(vlez_avgustValue) * 100;
                    HDG_avgust_proc = Convert.ToDouble(HDG_avgustValue) / Convert.ToDouble(vlez_avgustValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_avg.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void PPG_avg_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_avgust = PPG_avg.Text;
                    string vlez_avgust = avgust.Text;

                    if (int.TryParse(PPG_avgust, out int PPG_avgustValue) && int.TryParse(vlez_avgust, out int vlez_avgustValue))
                    {
                        int HDG_avgust_Value = vlez_avgustValue - PPG_avgustValue;
                        this.HDG_avg.Text = HDG_avgust_Value.ToString();
                        HDG_avgust_proc = Convert.ToDouble(HDG_avgust_Value) / Convert.ToDouble(vlez_avgustValue) * 100;
                        PPG_avgust_proc = Convert.ToDouble(PPG_avgustValue) / Convert.ToDouble(vlez_avgustValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.HDG_avg.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void HDG_sept_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_septemvri = HDG_sept.Text;
                string vlez_septemvri = septemvri.Text;

                if (int.TryParse(HDG_septemvri, out int HDG_septemvriValue) && int.TryParse(vlez_septemvri, out int vlez_septemvriValue))
                {
                    int PPG_septemvri_Value = vlez_septemvriValue - HDG_septemvriValue;
                    this.PPG_sept.Text = PPG_septemvri_Value.ToString();
                    PPG_septemvri_proc = Convert.ToDouble(PPG_septemvri_Value) / Convert.ToDouble(vlez_septemvriValue) * 100;
                    HDG_septemvri_proc = Convert.ToDouble(HDG_septemvriValue) / Convert.ToDouble(vlez_septemvriValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_sept.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void PPG_sept_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_septemvri = PPG_sept.Text;
                    string vlez_septemvri = septemvri.Text;

                    if (int.TryParse(PPG_septemvri, out int PPG_septemvriValue) && int.TryParse(vlez_septemvri, out int vlez_septemvriValue))
                    {
                        int HDG_septemvri_Value = vlez_septemvriValue - PPG_septemvriValue;
                        this.HDG_sept.Text = HDG_septemvri_Value.ToString();
                        HDG_septemvri_proc = Convert.ToDouble(HDG_septemvri_Value) / Convert.ToDouble(vlez_septemvriValue) * 100;
                        PPG_septemvri_proc = Convert.ToDouble(PPG_septemvriValue) / Convert.ToDouble(vlez_septemvriValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.HDG_sept.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void HDG_okt_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_oktomvri = HDG_okt.Text;
                string vlez_oktomvri = oktomvri.Text;

                if (int.TryParse(HDG_oktomvri, out int HDG_oktomvriValue) && int.TryParse(vlez_oktomvri, out int vlez_oktomvriValue))
                {
                    int PPG_oktomvri_Value = vlez_oktomvriValue - HDG_oktomvriValue;
                    this.PPG_okt.Text = PPG_oktomvri_Value.ToString();
                    PPG_oktomvri_proc = Convert.ToDouble(PPG_oktomvri_Value) / Convert.ToDouble(vlez_oktomvriValue) * 100;
                    HDG_oktomvri_proc = Convert.ToDouble(HDG_oktomvriValue) / Convert.ToDouble(vlez_oktomvriValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_okt.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void PPG_okt_TextChanged(object sender, EventArgs e)
        {

            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_oktomvri = PPG_okt.Text;
                    string vlez_oktomvri = oktomvri.Text;

                    if (int.TryParse(PPG_oktomvri, out int PPG_oktomvriValue) && int.TryParse(vlez_oktomvri, out int vlez_oktomvriValue))
                    {
                        int HDG_oktomvri_Value = vlez_oktomvriValue - PPG_oktomvriValue;
                        this.HDG_okt.Text = HDG_oktomvri_Value.ToString();
                        HDG_oktomvri_proc = Convert.ToDouble(HDG_oktomvri_Value) / Convert.ToDouble(vlez_oktomvriValue) * 100;
                        PPG_oktomvri_proc = Convert.ToDouble(PPG_oktomvriValue) / Convert.ToDouble(vlez_oktomvriValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.HDG_okt.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void HDG_noem_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_noemvri = HDG_noem.Text;
                string vlez_noemvri = noemvri.Text;

                if (int.TryParse(HDG_noemvri, out int HDG_noemvriValue) && int.TryParse(vlez_noemvri, out int vlez_noemvriValue))
                {
                    int PPG_noemvri_Value = vlez_noemvriValue - HDG_noemvriValue;
                    this.PPG_noem.Text = PPG_noemvri_Value.ToString();
                    PPG_noemvri_proc = Convert.ToDouble(PPG_noemvri_Value) / Convert.ToDouble(vlez_noemvriValue) * 100;
                    HDG_noemvri_proc = Convert.ToDouble(HDG_noemvriValue) / Convert.ToDouble(vlez_noemvriValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_noem.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void PPG_noem_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_noemvri = PPG_noem.Text;
                    string vlez_noemvri = noemvri.Text;

                    if (int.TryParse(PPG_noemvri, out int PPG_noemvriValue) && int.TryParse(vlez_noemvri, out int vlez_noemvriValue))
                    {
                        int HDG_noemvri_Value = vlez_noemvriValue - PPG_noemvriValue;
                        this.HDG_noem.Text = HDG_noemvri_Value.ToString();
                        HDG_noemvri_proc = Convert.ToDouble(HDG_noemvri_Value) / Convert.ToDouble(vlez_noemvriValue) * 100;
                        PPG_noemvri_proc = Convert.ToDouble(PPG_noemvriValue) / Convert.ToDouble(vlez_noemvriValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.HDG_noem.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void HDG_dek_TextChanged(object sender, EventArgs e)
        {
            if (_isUpdating) return;

            try
            {
                _isUpdating = true;

                string HDG_dekemvri = HDG_dek.Text;
                string vlez_dekemvri = dekemvri.Text;

                if (int.TryParse(HDG_dekemvri, out int HDG_dekemvriValue) && int.TryParse(vlez_dekemvri, out int vlez_dekemvriValue))
                {
                    int PPG_dekemvri_Value = vlez_dekemvriValue - HDG_dekemvriValue;
                    this.PPG_dek.Text = PPG_dekemvri_Value.ToString();
                    PPG_dekemvri_proc = Convert.ToDouble(PPG_dekemvri_Value) / Convert.ToDouble(vlez_dekemvriValue) * 100;
                    HDG_dekemvri_proc = Convert.ToDouble(HDG_dekemvriValue) / Convert.ToDouble(vlez_dekemvriValue) * 100;
                }
                else
                {
                    // Ako se vnese nevaliden input
                    this.PPG_dek.Text = "0";
                }
            }
            finally
            {
                _isUpdating = false;
            }
        }

        private void PPG_dek_TextChanged(object sender, EventArgs e)
        {
            {
                if (_isUpdating) return;

                try
                {
                    _isUpdating = true;

                    string PPG_dekemvri = PPG_dek.Text;
                    string vlez_dekemvri = dekemvri.Text;

                    if (int.TryParse(PPG_dekemvri, out int PPG_dekemvriValue) && int.TryParse(vlez_dekemvri, out int vlez_dekemvriValue))
                    {
                        int HDG_dekemvri_Value = vlez_dekemvriValue - PPG_dekemvriValue;
                        this.HDG_dek.Text = HDG_dekemvri_Value.ToString();
                        HDG_dekemvri_proc = Convert.ToDouble(HDG_dekemvri_Value) / Convert.ToDouble(vlez_dekemvriValue) * 100;
                        PPG_dekemvri_proc = Convert.ToDouble(PPG_dekemvriValue) / Convert.ToDouble(vlez_dekemvriValue) * 100;
                    }
                    else
                    {
                        // ako se vnese nevaliden input
                        this.HDG_dek.Text = "0";
                    }
                }
                finally
                {
                    _isUpdating = false;
                }
            }
        }

        private void PPG_nov_Load(object sender, EventArgs e)
        {

        }

        private void label16_Click(object sender, EventArgs e)
        {

        }

        private void den_jan_TextChanged(object sender, EventArgs e)
        {
            pochetok_jan = Convert.ToInt32(den_jan.Text);
        }

        private void den_fev_TextChanged(object sender, EventArgs e)
        {
            pochetok_fev = Convert.ToInt32(den_fev.Text);
        }

        private void den_mart_TextChanged(object sender, EventArgs e)
        {
            pochetok_mart = Convert.ToInt32(den_mart.Text);
        }

        private void den_april_TextChanged(object sender, EventArgs e)
        {
            pochetok_april = Convert.ToInt32(den_april.Text);
        }

        private void den_maj_TextChanged(object sender, EventArgs e)
        {
            pochetok_maj = Convert.ToInt32(den_maj.Text);
        }

        private void den_juni_TextChanged(object sender, EventArgs e)
        {
            pochetok_juni = Convert.ToInt32(den_juni.Text);
        }

        private void den_juli_TextChanged(object sender, EventArgs e)
        {
            pochetok_juli = Convert.ToInt32(den_juli.Text);
        }

        private void den_avgust_TextChanged(object sender, EventArgs e)
        {
            pochetok_avg = Convert.ToInt32(den_avgust.Text);
        }

        private void den_sept_TextChanged(object sender, EventArgs e)
        {
            pochetok_sep = Convert.ToInt32(den_sept.Text);
        }

        private void den_okt_TextChanged(object sender, EventArgs e)
        {
            pochetok_okt = Convert.ToInt32(den_okt.Text);
        }

        private void den_noem_TextChanged(object sender, EventArgs e)
        {
            pochetok_noem = Convert.ToInt32(den_noem.Text);
        }

        private void den_dek_TextChanged(object sender, EventArgs e)
        {
            pochetok_dek = Convert.ToInt32(den_dek.Text);
        }
    }
}
