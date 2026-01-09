<?php

namespace Office365PostSMTP;

class TokenCache
{
    private $config;

    public function __construct()
    {
        $this->config = $config = get_option( \Post_Smtp_Office365::OAUTH_OPTIONS );
    }

    public function storeTokens($access_token, $refresh_token, $expires)
    {
        $this->config['access_token'] = $access_token;
        $this->config['refresh_token'] = $refresh_token;
        $this->config['token_expires'] = $expires;

        update_option( \Post_Smtp_Office365::OAUTH_OPTIONS, $this->config );
    }

    public function clearTokens()
    {
        unset($this->config['access_token']);
        unset($this->config['refresh_token']);
        unset($this->config['token_expires']);

        update_option( \Post_Smtp_Office365::OAUTH_OPTIONS, $this->config );
    }

    public function getAccessToken()
    {
        // Check if tokens exist
        if (empty($this->config['access_token']) ||
            empty($this->config['refresh_token']) ||
            empty($this->config['token_expires'])
        ) {
            return '';
        }
        
        
        // Check if token is expired
        //Get current time + 5 minutes (to allow for time differences)
        $now = time() + 300;
        //$now =  $this->config['token_expires'];
       
        if ($this->config['token_expires'] <= $now) {
            // Token is expired (or very close to it)
            // so let's refresh

            // Initialize the OAuth client
            $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );

            $app_id = isset( $options[ Transport::OPTION_APP_ID ] ) ? base64_decode($options[ Transport::OPTION_APP_ID ] ) : '';
            $app_password = isset( $options[ Transport::OPTION_APP_PASSWORD ] ) ? base64_decode($options[ Transport::OPTION_APP_PASSWORD ] ) : '';

            $postmanOffice365 = new \Post_Smtp_Office365();
            // Initialize the OAuth client
            $oauthClient = $postmanOffice365->get_office365_configuration();
            
            $newTokens = $postmanOffice365->dispatchOffice365TokenRequest('refresh_token', array(
                'refresh_token' => $this->config['refresh_token']
            ));
           
            $this->storeTokens($newTokens['access_token'], $newTokens['refresh_token'], $newTokens['expires_in']);
            
            return $newTokens['access_token'];
        } else {
            // Token is still valid, just return it
            return $this->config['access_token'];
        }
    }
}
