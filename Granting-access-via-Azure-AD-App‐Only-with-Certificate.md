# Demonstrates how to authenticate SharePoint API via client certificate flow



### Steps:

1.  generate Self-Signed SSL Certificate
     - generate a _private_ key:  `openssl genrsa -out private.key 2048`
     - generate a _public_ key:  `openssl req -new -x509 -key private.key -out publickey.cer -days 365`
2.  upload the `publickey.cer` to your app in the Azure portal and note the displayed thumbprint for the certificate
3.  initialize `ClientContext` instance and pass thumbprint and the contents of private.key along with tenantName and clientId into `withClientCertificate` method as demonstrated below
 


### Example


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