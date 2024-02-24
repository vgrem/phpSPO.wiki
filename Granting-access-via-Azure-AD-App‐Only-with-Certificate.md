# Demonstrates how to authenticate SharePoint API via client certificate flow (Azure AD app-only)



## Steps:

### 1. Registering the new application in Azure AD

Navigate to [Microsoft Azure portal](https://portal.azure.com/) and register an Azure AD application in the Azure Active Directory tenant that is linked to your Office 365 tenant. Refer [this documentation](https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins-modernize/from-acs-to-aad-apps#manually-registering-a-new-application-in-azure-ad) for a more details. 

> Once application has been created, collect `Client Id`

![image](https://github.com/vgrem/phpSPO/assets/1596072/86340727-b310-407a-ac91-7edb808b75cb)




### 2. Configuring an X.509 Certificate for the application

To create a self signed certificate:

   - generate a _private_ key:  `openssl genrsa -out private.key 2048`
   - generate a _public_ key:  `openssl req -new -x509 -key private.key -out publickey.cer -days 365`

2.  upload the `publickey.cer` to your app in the Azure portal and note the displayed thumbprint for the certificate


![image](https://github.com/vgrem/phpSPO/assets/1596072/11195dc2-d184-4764-8fcb-8c8dd1957e1a)


### 3. Granting permissions to the application 

Under `API permissions` in the left menu bar, click on the `Add a permission` button. Here you choose the permissions that you will grant to this application. Choose i.e.:

```
SharePoint
   Application permissions
     Sites
       `Sites.FullControl.All
```

Click on `Add permissions` button to add the permissions to your application. 
And finally, since `Sites.FullControl.All` application permission require admin consent in a tenant before it can be used, click `Grant admin consent for {{organization name}}` button and confirm the action by clicking on the "Yes" button that appears at the top.

![image](https://github.com/vgrem/phpSPO/assets/1596072/0d613cc7-cdd9-42d0-9011-3d75a5212bca)


### 4. Consuming certificate credentials with library    

The example demonstrate how to initialize `ClientContext` instance and pass certificate credentials:


```php
use Office365\SharePoint\ClientContext;

$siteUrl = "https://contoso.sharepoint.com";  //site or web absolute url 
$tenant = "contoso.onmicrosoft.com"; //tenant id or name
$thumbprint = "--thumbprint goes here--";
$clientId = "--client app id goes here--";
$privateKetPath = "-- path to private.key file--"
$privateKey = file_get_contents($privateKetPath);

$ctx = (new ClientContext($siteUrl))->withClientCertificate(
    $tenant, $clientId, $privateKey, $thumbprint);

$whoami = $ctx->getWeb()->getCurrentUser()->get()->executeQuery();
print $whoami->getLoginName();
```

## References 

 * [Granting access via Azure AD App-Only](https://learn.microsoft.com/en-us/sharepoint/dev/solution-guidance/security-apponly-azuread)
 * [Upgrading SharePoint applications from Azure Access Control Service to Azure Active Directory](https://learn.microsoft.com/en-us/sharepoint/dev/sp-add-ins-modernize/from-acs-to-aad-apps)
 