// ###########################################
// # Azure Windows VM creation using Bicep
// ###########################################
// # Version | Author     | Change Description
// # 1.0.0   | Bharathi V | Initial Version
// ###########################################
 
 
param location string = 'West Europe'
param vmName string = 'FR-PG-P-AP033'
param vmIp string = '10.196.83.25'
param vnetName string = 'vnet-euw-fr-pg-p-uipath'
param subnetName string = 'snet-euw-fr-pg-p-uipath'
param storageAccountType string = 'Premium_LRS'
param vmSize string = 'Standard_D4s_v3'
param adminUsername string = 'winadmin'
@secure()
param adminPassword string
param offer string = 'WindowsServer'
param sku string = '2019-Datacenter'
param publisher string = 'MicrosoftWindowsServer'
param osDiskSize int = 128
param os string = 'win'
param marketplace string = 'noncis'
param vmResourceGroup string = 'rg-euw-fr-pg-p-uipath'
param subid string = '1b31c489-a9e8-400f-9776-0035ff3f9526'
 
@description('Is VM Details Verified')
param deployVirtualMachine string

 var dataDiskDetails = [
   {
     size: 80
     storageAccountType: 'Premium_LRS'
   }
 ]

var nicName = '${vmName}-nic'
var subnetId = '/subscriptions/${subid}/resourceGroups/${vmResourceGroup}/providers/Microsoft.Network/virtualNetworks/${vnetName}/subnets/${subnetName}'
//var subnetId = '/subscriptions/3321ad52-453c-4754-ab73-56621bb56434/resourceGroups/rg-es-pg-vnet-p/providers/Microsoft.Network/virtualNetworks/VNET01-ES-PG-VNET-P/subnets/SUB01-VNET01-ES-PG-VM-P' 
 
resource nic 'Microsoft.Network/networkInterfaces@2021-03-01' = if(deployVirtualMachine == 'yes') {
  name: nicName
  location: location
  properties: {
    ipConfigurations: [{
      name: 'ipConfig1'
      properties: {
        privateIPAllocationMethod: 'Static'
        privateIPAddress: vmIp
        subnet: {
          id: subnetId
        }
      }
    }]
  }
}
 
resource vm 'Microsoft.Compute/virtualMachines@2021-03-01' = if(deployVirtualMachine == 'yes') {
  name: vmName
  location: location
  plan: marketplace == 'cis' ? {
    name: sku
    publisher: publisher
    product: offer
  } : null
  properties: {
    hardwareProfile: {
      vmSize: vmSize
    }
    osProfile: {
      computerName: vmName
      adminUsername: adminUsername
      adminPassword: adminPassword
      windowsConfiguration: os == 'win' ? {
        enableAutomaticUpdates: false
        patchSettings: {
          enableHotpatching: false
          patchMode: 'Manual'
        }
      } : null
      linuxConfiguration: os == 'lin' ? {
        disablePasswordAuthentication: false
        provisionVMAgent: true
        patchSettings: {
          patchMode: 'Manual'
          assessmentMode: 'Manual'
        }
      } : null
    }
    storageProfile: {
      imageReference: {
        offer: offer
        publisher: publisher
        sku: sku
        version: 'latest'
      }
      osDisk: {
        name: '${vmName}-osDisk'
        caching: 'ReadWrite'
        createOption: 'FromImage'
        diskSizeGB: osDiskSize
        managedDisk: {
          storageAccountType: storageAccountType
        }
      }
      dataDisks: [
        for (dataDiskDetail, i) in dataDiskDetails: {
          name: '${vmName}-dataDisk${i}'
          caching: 'None'
          diskSizeGB: dataDiskDetail.size
          createOption: 'Empty'
          lun: i
          managedDisk: {
            storageAccountType: dataDiskDetail.storageAccountType
          }
        }
      ]
    }
    networkProfile: {
      networkInterfaces: [{
        id: nic.id
        properties: {
          deleteOption: 'Detach'
        }
      }]
    }
  }
}
 
output vmIp string = nic.properties.ipConfigurations[0].properties.privateIPAddress
output vmName string = vm.name
