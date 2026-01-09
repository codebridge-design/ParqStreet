<?php

if ( !defined( 'ABSPATH' ) ) {
    exit;
    // Exit if accessed directly
}

/*
 * Plugin Name: Office 365 for Post SMTP Extension
 * Plugin URI: https://postmansmtp.com/extensions/office-365-extension-for-post-smtp/
 * Description: Start to send emails with Office365 API with the most powerful mailer plugin - <a target="_blank" href="https://wordpress.org/plugins/post-smtp/">Post SMTP</a>
 * Version: 1.3.2
 * Update URI: https://api.freemius.com
 * Author: Post SMTP
 * Text Domain: post-smtp-office365
 * Author URI: https://postmansmtp.com
 * Class: Post_Smtp_Office365
 * License: GPLv2 or later
 * License URI: http://www.gnu.org/licenses/gpl-2.0.html
 */
if ( !function_exists( 'pseo_fs' ) ) {
    // Create a helper function for easy SDK access.
    function pseo_fs()
    {
        global  $pseo_fs ;
        
        if ( !isset( $pseo_fs ) ) {
            // Include Freemius SDK.
            
            if ( file_exists( dirname( dirname( __FILE__ ) ) . '/post-smtp/freemius/start.php' ) ) {
                // Try to load SDK from parent plugin folder.
                require_once dirname( dirname( __FILE__ ) ) . '/post-smtp/freemius/start.php';
            } else {
                if ( file_exists( dirname( dirname( __FILE__ ) ) . '/post-smtp-premium/freemius/start.php' ) ) {
                    // Try to load SDK from premium parent plugin folder.
                    require_once dirname( dirname( __FILE__ ) ) . '/post-smtp-premium/freemius/start.php';
                }
            }
            
            $pseo_fs = fs_dynamic_init( array(
                'id'               => '10462',
                'slug'             => 'post-smtp-extension-office365',
                'type'             => 'plugin',
                'public_key'       => 'pk_da92a587a7f58757bab54cdcd8a07',
                'is_premium'       => true,
                'is_premium_only'  => true,
                'has_paid_plans'   => true,
                'is_org_compliant' => false,
                'parent'           => array(
                'id'         => '10461',
                'slug'       => 'post-smtp',
                'public_key' => 'pk_28fcefa3d0ae86f8cdf6b7f71c0cc',
                'name'       => 'Post SMTP Mailer',
            ),
                'menu'             => array(
                'first-path' => 'admin.php?page=postman',
                'support'    => false,
            ),
                'is_live'          => true,
            ) );
        }
        
        return $pseo_fs;
    }

}
function pseo_fs_is_parent_active_and_loaded()
{
    // Check if the parent's init SDK method exists.
    return function_exists( 'ps_fs' );
}

function pseo_fs_is_parent_active()
{
    $active_plugins = get_option( 'active_plugins', array() );
    
    if ( is_multisite() ) {
        $network_active_plugins = get_site_option( 'active_sitewide_plugins', array() );
        $active_plugins = array_merge( $active_plugins, array_keys( $network_active_plugins ) );
    }
    
    foreach ( $active_plugins as $basename ) {
        if ( 0 === strpos( $basename, 'post-smtp/' ) || 0 === strpos( $basename, 'post-smtp-premium/' ) ) {
            return true;
        }
    }
    return false;
}

function pseo_fs_init()
{
    
    if ( pseo_fs_is_parent_active_and_loaded() ) {
        // Init Freemius.
        pseo_fs();
        // Signal that the add-on's SDK was initiated.
        do_action( 'pseo_fs_loaded' );
        // Parent is active, add your init code here.
    } else {
        // Parent is inactive, add your error handling here.
    }

}


if ( pseo_fs_is_parent_active_and_loaded() ) {
    // If parent already included, init add-on.
    pseo_fs_init();
} else {
    
    if ( pseo_fs_is_parent_active() ) {
        // Init add-on only after the parent is loaded.
        add_action( 'ps_fs_loaded', 'pseo_fs_init' );
    } else {
        // Even though the parent is not activated, execute add-on for activation / uninstall hooks.
        pseo_fs_init();
    }

}

require 'vendor/autoload.php';
require_once 'inc/functions.php';
require_once 'inc/OAuthOffice365.php';
require_once 'inc/NewWizard.php';
define( 'PSO365_ASSETS', plugin_dir_url( __FILE__ ) . 'assets/' );
use  Office365PostSMTP\Transport ;
/**
 * Post_Smtp_Office365
 */
class Post_Smtp_Office365
{
    const  FILE = __FILE__ ;
    const  STATE = 'office365_oauth_state' ;
    const  OAUTH_OPTIONS = 'postman_office365_oauth' ;
    /**
     * __construct
     *
     * @return void
     */
    public function __construct()
    {
        $this->validate();
    }
    
    /**
     * Validate this Plugin Dependencies
     *
     * @since 1.0.1
     * @version 1.0
     */
    public function validate()
    {
        if ( !function_exists( 'is_plugin_active' ) ) {
            include_once ABSPATH . 'wp-admin/includes/plugin.php';
        }
        
        if ( !is_plugin_active( 'post-smtp/postman-smtp.php' ) ) {
            add_action( 'admin_notices', array( $this, 'main_notice' ) );
        } elseif ( is_plugin_active( 'post-smtp/postman-smtp.php' ) ) {
            $plugin_data = get_plugin_data( WP_PLUGIN_DIR . '/post-smtp/postman-smtp.php' );
            
            if ( version_compare( $plugin_data['Version'], '2.1', '<' ) ) {
                add_action( 'admin_notices', array( $this, 'version_notice' ) );
            } else {
                $this->init();
            }
        
        }
    
    }
    
    /**
     * Throws notice of Post SMTP Missing
     *
     * @since 1.0.1
     * @version 1.0
     */
    public function main_notice()
    {
        ?>
        <div class="notice notice-error is-dismissible">
            <p>In order to use Office365 Extenstion, make sure Installed and Active <a href='https://wordpress.org/plugins/post-smtp/' target="_blank">Post SMTP</a></p>
        </div>
        <?php 
    }
    
    /**
     * Version Compatiblity issue
     *
     * @since 1.0.1
     * @version 1.0
     */
    public function version_notice()
    {
        ?>
        <div class="notice notice-error is-dismissible">
            <p>In order to use Office365 Extenstion, Update <a href='https://wordpress.org/plugins/post-smtp/' target="_blank">Post SMTP</a> to latest Version.</p>
        </div>
        <?php 
    }
    
    /**
     * Finally initilize Plugin :) 
     *
     * @since 1.0
     * @version 1.0
     */
    private function init()
    {
        $this->include_files();
        $this->hooks();
    }
    
    /**
     * Include Files
     *
     * @since 1.0
     * @version 1.0
     */
    private function include_files()
    {
    }
    
    /**
     * Action Hooks and Filters
     *
     * @since 1.0
     * @version 1.0
     */
    private function hooks()
    {
        add_filter( 'plugin_action_links_' . plugin_basename( self::FILE ), array( $this, 'add_plugin_row_links' ) );
        // No need for the default ouath handle
        remove_action( 'init', [ 'PostmanAdminController', 'handleAuthorizationGrant' ] );
        add_action( 'post_smtp_handle_oauth', [ $this, 'handle_oauth' ] );
        add_filter( 'post_smtp_oauth_actions', [ $this, 'print_action' ] );
        add_filter(
            'post_smtp_sanitize',
            [ $this, 'sanitize_options' ],
            10,
            3
        );
        add_action( 'post_smtp_settings_sections', [ $this, 'add_custom_section' ] );
        //Control Test email args
        add_filter( 'postman_test_email_args', array( $this, 'postman_test_email_args' ) );
        //Transport Registry
        add_action( 'postsmtp_register_transport', array( $this, 'ps_register_office365' ) );
        add_action( 'post_smtp_after_reset_plugin', array( $this, 'reset_office365' ) );
    }
    
    /**
     * handle_oauth
     *
     * @param  PostmanMessage $messageHandler
     * @return void
     */
    public function handle_oauth( $messageHandler )
    {
        // Authorization code should be in the "code" query param
        $message = '';
        $redirect_uri = admin_url( "admin.php?page=postman/configuration_wizard&socket=office365_api&step=2" );
        
        if ( isset( $_GET['code'] ) ) {
            // Check that state matches
            $state = get_transient( self::STATE );
            
            if ( empty($_GET['state']) || $_GET['state'] !== $state ) {
                $message = "⚠️There was an unexpected error. To reconnect, please click the <b>Connect to Office 365</b> button again";
                $messageHandler->addError( $message );
                //Let's redirect to New Wizard
                
                if ( !apply_filters( 'post_smtp_legacy_wizard', true ) ) {
                    wp_redirect( "{$redirect_uri}&msg={$message}" );
                    exit;
                }
                
                return;
            }
            
            // Clear saved state
            delete_transient( self::STATE );
            // Initialize the OAuth client
            $code = sanitize_text_field( $_GET['code'] );
            // Initialize the OAuth client
            $tokens = $this->createOffice365TokenRequest( $code );
            
            if ( !isset( $tokens['access_token'] ) || !isset( $tokens['refresh_token'] ) || !isset( $tokens['expires_in'] ) ) {
                $message = __( 'Error retrieving access token.', 'post-smtp-office365' );
                $messageHandler->addError( $message );
                //Let's redirect to New Wizard
                
                if ( !apply_filters( 'post_smtp_legacy_wizard', true ) ) {
                    wp_redirect( "{$redirect_uri}&message={$message}" );
                    exit;
                }
                
                return;
            }
            
            $tokenCache = new Office365PostSMTP\TokenCache();
            $message = __( 'The OAuth 2.0 authorization was successful. Ready to send e-mail.', 'post-smtp-office365' );
            $tokenCache->storeTokens( @$tokens['access_token'], @$tokens['refresh_token'], @$tokens['expires_in'] );
            $messageHandler->addMessage( $message );
            //Let's redirect to New Wizard
            
            if ( !apply_filters( 'post_smtp_legacy_wizard', true ) ) {
                wp_redirect( "{$redirect_uri}&msg={$message}&success=1" );
                exit;
            }
        
        } elseif ( isset( $_GET['error'] ) ) {
            $message = __( 'ERROR: ', 'post-smtp-office365' ) . $_GET['error'] . ' - ' . $_GET['error_description'];
            $messageHandler->addError( $message );
            //Let's redirect to New Wizard
            
            if ( !apply_filters( 'post_smtp_legacy_wizard', true ) ) {
                wp_redirect( "{$redirect_uri}&msg={$message}" );
                exit;
            }
        
        }
    
    }
    
    /**
     * print_action
     *
     * @param  mixed $oauth_link
     * @return void
     */
    public function print_action( $oauth_link )
    {
        $options = get_option( PostmanOptions::POSTMAN_OPTIONS );
        $config = get_option( self::OAUTH_OPTIONS );
        if ( !$config || empty($config) ) {
            post_smtp_pffice365_activate();
        }
        $isConfigured = !empty($options[Transport::OPTION_APP_ID]) && !empty($options[Transport::OPTION_APP_PASSWORD]);
        if ( !$isConfigured ) {
            return $oauth_link;
        }
        // Initialize the OAuth client
        $oauthClient = $this->get_office365_configuration();
        $PostmanClient = new OAuthOffice365( $oauthClient );
        $state = get_transient( self::STATE );
        // Save client state so we can validate in response
        
        if ( $state === false ) {
            $state = bin2hex( random_bytes( 32 / 2 ) );
            set_transient( self::STATE, $state, 5 * MINUTE_IN_SECONDS );
        }
        
        // Generate the auth URL
        $authorizationUrl = $PostmanClient->getOffice365AuthURL( array(
            'state' => $state,
        ) );
        $htmlTag = ( $isConfigured ? 'a' : 'div' );
        $htmlTag = ( empty($config['refresh_token']) ? $htmlTag : 'span' );
        $text = ( empty($config['refresh_token']) ? __( 'Grant Office 365 Permission', 'post-smtp-office365' ) : __( 'Office 365 is configured!', 'post-smtp-office365' ) );
        return sprintf(
            '<%s href="%s" class="welcome-icon office365_auth_link">%s</%s>',
            $htmlTag,
            esc_url( $authorizationUrl ),
            $text,
            $htmlTag
        );
    }
    
    /**
     * @param $links
     * @return array
     */
    public function add_plugin_row_links( $links )
    {
        // only administrators should be able to trigger this
        
        if ( PostmanUtils::isAdmin() ) {
            $mylinks = array( sprintf( '<a href="%s" class="postman_settings">%s</a>', PostmanUtils::getSettingsPageUrl(), __( 'Settings', 'post-smtp' ) ), sprintf( '<a href="%s" class="postman_settings">%s</a>', 'https://postmansmtp.com', __( 'Visit us', 'post-smtp' ) ) );
            return array_merge( $mylinks, $links );
        }
    
    }
    
    /**
     * @param $new_input
     * @param $input
     * @param PostmanInputSanitizer $sanitize
     * @return mixed
     */
    public function sanitize_options( $new_input, $input, $sanitize )
    {
        $options = get_option( PostmanOptions::POSTMAN_OPTIONS );
        $app_id = ( isset( $options[Transport::OPTION_APP_ID] ) ? $options[Transport::OPTION_APP_ID] : '' );
        $app_password = ( isset( $options[Transport::OPTION_APP_PASSWORD] ) ? $options[Transport::OPTION_APP_PASSWORD] : '' );
        $sanitize->sanitizePassword(
            'Office365 App ID',
            Transport::OPTION_APP_ID,
            $input,
            $new_input,
            base64_decode( $app_id )
        );
        $sanitize->sanitizePassword(
            'Office365 App Password',
            Transport::OPTION_APP_PASSWORD,
            $input,
            $new_input,
            base64_decode( $app_password )
        );
        return $new_input;
    }
    
    public function add_custom_section()
    {
        print '<div id="office365_settings" class="authentication_setting non-basic non-oauth2">';
        do_settings_sections( Transport::AUTH_OPTIONS );
        print '</div>';
    }
    
    /**
     * FOR TEST MAIL ONLY | Making Email compatible to Office365
     *
     * @since 1.0
     * @version 1.0
     */
    public function postman_test_email_args( $mail )
    {
        unset( $mail['header'] );
        //Making Header compatible to Office365
        $mail['header'][] = "Content-Type: multipart/alternative;\r\n";
        $mail['header'][] = "MIME-Version: 1.0\r\n";
        $mail['message'] = explode( PostmanMessage::EOL, $mail['message'] );
        //Unsetting useless mail body, was breaking office365's main body
        for ( $i = 0 ;  $i < 10 ;  $i++ ) {
            unset( $mail['message'][$i] );
        }
        $mail['message'] = implode( PostmanMessage::EOL, $mail['message'] );
        return $mail;
    }
    
    /**
     * Registers Office365 Transport
     * 
     * @since 1.0
     * @version 1.0
     */
    public function ps_register_office365( $postman_transport_registry )
    {
        if ( pseo_fs()->can_use_premium_code() ) {
            $postman_transport_registry->registerTransport( new Transport( Postman::$rootPlugin ) );
        }
    }
    
    /**
     * Resets Office365
     * 
     * @since 1.0.2
     * @version 1.0
     */
    public function reset_office365()
    {
        //Restore to new
        $redirect_uri = admin_url();
        $options = [
            'OAUTH_REDIRECT_URI'       => $redirect_uri,
            'OAUTH_SCOPES'             => 'openid profile offline_access Mail.Send Mail.Send.Shared',
            'OAUTH_AUTHORITY'          => 'https://login.microsoftonline.com/common',
            'OAUTH_AUTHORIZE_ENDPOINT' => '/oauth2/v2.0/authorize',
            'OAUTH_TOKEN_ENDPOINT'     => '/oauth2/v2.0/token',
        ];
        update_option( self::OAUTH_OPTIONS, $options );
    }
    
    /**
     * createOffice365TokenRequest
     *
     * @param  mixed $authCode
     * @return void
     */
    public function createOffice365TokenRequest( $authCode )
    {
        return $this->dispatchOffice365TokenRequest( 'authorization_code', array(
            'code' => $authCode,
        ) );
    }
    
    /**
     * dispatchOffice365TokenRequest
     *
     * @param  mixed $type
     * @param  mixed $params
     * @return void
     */
    public function dispatchOffice365TokenRequest( $type, $params )
    {
        $oauthClient = $this->get_office365_configuration();
        $postmanClient = new OAuthOffice365( $oauthClient );
        try {
            $tokens = $postmanClient->getOffice365AccessToken( $type, $params );
            return $tokens;
        } catch ( \Exception $exception ) {
            return new \WP_Error( 423, $exception->getMessage() );
        }
    }
    
    /**
     * get_office365_configuration
     *
     * @return void
     */
    public function get_office365_configuration()
    {
        $options = get_option( PostmanOptions::POSTMAN_OPTIONS );
        $config = get_option( self::OAUTH_OPTIONS );
        $app_id = ( isset( $options[Transport::OPTION_APP_ID] ) ? base64_decode( $options[Transport::OPTION_APP_ID] ) : '' );
        $app_password = ( isset( $options[Transport::OPTION_APP_PASSWORD] ) ? base64_decode( $options[Transport::OPTION_APP_PASSWORD] ) : '' );
        $data = array(
            'clientId'                => @$app_id,
            'clientSecret'            => @$app_password,
            'redirectUri'             => @$config['OAUTH_REDIRECT_URI'],
            'urlAuthorize'            => @$config['OAUTH_AUTHORITY'] . $config['OAUTH_AUTHORIZE_ENDPOINT'],
            'urlAccessToken'          => @$config['OAUTH_AUTHORITY'] . $config['OAUTH_TOKEN_ENDPOINT'],
            'urlResourceOwnerDetails' => '',
            'scopes'                  => @$config['OAUTH_SCOPES'],
        );
        return $data;
    }

}
register_activation_hook( __FILE__, 'post_smtp_pffice365_activate' );
/**
* `register_activation_hook` call-back
*/
function post_smtp_pffice365_activate()
{
    
    if ( class_exists( 'PostmanOptions' ) ) {
        $redirect_uri = admin_url();
        $options = get_option( PostmanOptions::POSTMAN_OPTIONS, [] );
        $args = [
            Transport::OPTION_APP_ID       => '',
            Transport::OPTION_APP_PASSWORD => '',
        ];
        $options = wp_parse_args( $options, $args );
        update_option( PostmanOptions::POSTMAN_OPTIONS, $options );
        $options = [
            'OAUTH_REDIRECT_URI'       => $redirect_uri,
            'OAUTH_SCOPES'             => 'openid profile offline_access Mail.Send Mail.Send.Shared',
            'OAUTH_AUTHORITY'          => 'https://login.microsoftonline.com/common',
            'OAUTH_AUTHORIZE_ENDPOINT' => '/oauth2/v2.0/authorize',
            'OAUTH_TOKEN_ENDPOINT'     => '/oauth2/v2.0/token',
        ];
        update_option( Post_Smtp_Office365::OAUTH_OPTIONS, $options );
    }

}

new Post_Smtp_Office365();

if ( pseo_fs_is_parent_active_and_loaded() && function_exists( 'pseo_fs' ) ) {
    pseo_fs()->add_action( 'after_uninstall', 'pseo_fs_uninstall_cleanup' );
    function pseo_fs_uninstall_cleanup()
    {
        
        if ( class_exists( 'PostmanOptions' ) ) {
            $options = get_option( PostmanOptions::POSTMAN_OPTIONS, [] );
            $args = [
                Transport::OPTION_APP_ID       => '',
                Transport::OPTION_APP_PASSWORD => '',
            ];
            $options = wp_parse_args( $options, $args );
            update_option( PostmanOptions::POSTMAN_OPTIONS, $options );
        }
    
    }

}
