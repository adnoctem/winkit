@{
  Domain       = 'winkit.test'
  User         = 'WINKIT\Administrator'
  Root         = 'E:\VMs\Winkit-Lab'
  Controllers  = @(
    @{
      Name = 'LAB-DC01'
      Ip   = '192.168.136.21'
      Mac  = '00-50-56-24-18-10'
    }
    @{
      Name = 'LAB-DC02'
      Ip   = '192.168.136.22'
      Mac  = '00-50-56-24-18-14'
    }
  )
  Exchange     = @{
    Name = 'LAB-MX02'
    Ip   = '192.168.136.138'
    Mac  = '00-50-56-24-18-13'
  }
  Organization = 'WinkitLab'
  # Local parts of two dedicated, non-forwarding test mailboxes.
  Mailboxes    = @('flow-a', 'flow-b')
}
