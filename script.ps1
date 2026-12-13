(Get-Content status.txt | Select-String '===DATA===' -Context 0,15).Context.PostContext | ForEach-Object { $_.ToString() }
