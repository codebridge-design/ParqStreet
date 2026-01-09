<?php

namespace Office365PostSMTP;

if ( ! defined( 'ABSPATH' ) ) {
    exit; // Exit if accessed directly
}

class Transport extends \PostmanAbstractModuleTransport implements \PostmanModuleTransport {
    const SLUG = 'office365_api';
    const PORT = 443;
    const HOST = 'smtp.office365.com';
    const PRIORITY = 8000;
    const AUTH_OPTIONS = 'postman_office365_auth_options';
    const AUTH_SECTION = 'postman_office365_auth_section';

    const OPTION_APP_ID = 'office365_app_id';
    const OPTION_APP_PASSWORD = 'office365_app_password';

    /**
     *
     * @param mixed $rootPluginFilenameAndPath
     */
    public function __construct( $rootPluginFilenameAndPath ) {
        parent::__construct( $rootPluginFilenameAndPath );

        // add a hook on the plugins_loaded event
        add_action( 'admin_init', array(
            $this,
            'on_admin_init',
        ) );
        $this->options = get_option( \PostmanOptions::POSTMAN_OPTIONS );
    }

    public function getProtocol() {
        return 'https';
    }

    // this should be standard across all transports
    public function getSlug() {
        return self::SLUG;
    }
    public function getName() {
        return __( 'Office365 API', 'post-smtp-office365' );
    }
    /**
     * v0.2.1
     *
     * @return string
     */
    public function getHostname() {
        $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );

        return self::HOST;
    }
    /**
     * v0.2.1
     *
     * @return int
     */
    public function getPort() {
        return self::PORT;
    }
    /**
     * v1.7.0
     *
     * @return string
     */
    public function getTransportType() {
        return 'office365_api';
    }

    /**
     * (non-PHPdoc)
     *
     * @see PostmanModuleTransport::createMailEngine()
     */
    public function createMailEngine() {
        $engine = new Engine();
        
        return $engine;
    }
    public function getDeliveryDetails() {
        /* translators: where (1) is the secure icon and (2) is the transport name */
        return sprintf( __( 'Post SMTP will send mail via the <b>%1$s %2$s</b>.', 'post-smtp-office365' ), '🔐', $this->getName() );
    }

    /**
     *
     * @param mixed $data
     */
    public function prepareOptionsForExport( $data ) {
        $data = parent::prepareOptionsForExport( $data );
        $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );

        $data [ self::OPTION_APP_ID ] = base64_decode( $options[ self::OPTION_APP_ID ] );
        $data [ self::OPTION_APP_PASSWORD ] = base64_decode( $options[ self::OPTION_APP_PASSWORD ] );

        return $data;
    }

    /**
     * Validate the settings when you save
     *
     * @return array
     */
    protected function validateTransportConfiguration() {
        $messages = parent::validateTransportConfiguration();
        $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );

        $access_key = isset( $options[ self::OPTION_APP_ID ] ) ? $options[ self::OPTION_APP_ID ]: '';
        $secret_access_key = isset( $options[ self::OPTION_APP_PASSWORD ] ) ? $options[ self::OPTION_APP_PASSWORD ] : '';

        if ( empty( $access_key ) ) {
            array_push( $messages, __( 'Application (client) ID can not be empty', 'post-smtp-office365' ) . '.' );
            $this->setNotConfiguredAndReady();
        }

        if ( empty( $secret_access_key ) ) {
            array_push( $messages, __( 'Value (APP Secret) can not be empty', 'post-smtp-office365' ) . '.' );
            $this->setNotConfiguredAndReady();
        }

        return $messages;
    }

    /**
     * (non-PHPdoc)
     *
     * @see PostmanModuleTransport::getConfigurationBid()
     */
    public function getConfigurationBid( \PostmanWizardSocket $hostData, $userAuthOverride, $originalSmtpServer ) {
        $recommendation = array();
        $recommendation ['priority'] = 0;
        $recommendation ['transport'] = self::SLUG;
        $recommendation ['hostname'] = null; // scribe looks this
        $recommendation ['label'] = $this->getName();
        if ( $hostData->hostname == $this->getHostname() && $hostData->port == self::PORT ) {
            $recommendation ['priority'] = self::PRIORITY;
            /* translators: where variables are (1) transport name (2) host and (3) port */
            $recommendation ['message'] = sprintf( __( ('Postman recommends the %1$s to host %2$s on port %3$d.') ), $this->getName(), $this->getHostname(), self::PORT );
        }
        return $recommendation;
    }

    /**
     *
     * @param mixed $hostname
     * @param mixed $response
     */
    public function populateConfiguration( $hostname ) {
        $response = parent::populateConfiguration( $hostname );
        return $response;
    }

    /**
     * Print The option to select when you choose the transport in the wizard
     *
     * @param PostmanWizardSocket $socket
     * @param $winningRecommendation
     * @param $userSocketOverride
     * @param $userAuthOverride
     * @return array
     */
    public function createOverrideMenu( \PostmanWizardSocket $socket, $winningRecommendation, $userSocketOverride, $userAuthOverride ) {
        $overrideItem = parent::createOverrideMenu( $socket, $winningRecommendation, $userSocketOverride, $userAuthOverride );
        // push the authentication options into the $overrideItem structure
        $overrideItem ['auth_items'] = array(
            array(
                'selected' => true,
                'name' => __( 'Office365 Credentials', 'post-smtp-office365' ),
                'value' => 'office365_api_key',
            ),
        );
        return $overrideItem;
    }

    /**
     * On admin init - create settings and run scripts
     */
    public function on_admin_init() {
        // only administrators should be able to trigger this
        if ( \PostmanUtils::isAdmin() ) {
            $this->addSettings();
            $this->registerStylesAndScripts();
        }
    }

    /**
     * Create the settings for the plugin
     */
    public function addSettings() {
        // the Auth section
        add_settings_section( self::AUTH_SECTION, __( 'Authentication', 'post-smtp-office365' ), array(
            $this,
            'printAuthSectionInfo',
        ), self::AUTH_OPTIONS );

        add_settings_field( self::OPTION_APP_ID, __( 'Application (client) ID', 'post-smtp-office365' ), array(
            $this,
            'api_key_callback',
        ), self::AUTH_OPTIONS, self::AUTH_SECTION );

        add_settings_field( self::OPTION_APP_PASSWORD, __( 'Value (APP Secret)', 'post-smtp-office365' ), array(
            $this,
            'secret_key_callback',
        ), self::AUTH_OPTIONS, self::AUTH_SECTION );

        add_settings_field( 'office365_redirect_uri', __( 'Redirect URI', 'post-smtp-office365' ), array(
            $this,
            'redirect_uri',
        ), self::AUTH_OPTIONS, self::AUTH_SECTION  );

    }

    public function printAuthSectionInfo() {
        /* Translators: Where (1) is the service URL and (2) is the service name and (3) is a api key URL */
        printf( '<p id="wizard_office365_auth_help">%s</p>', sprintf( __( 'Create an account at <a href="%1$s" target="_blank">%2$s</a> and enter the account id and secret below.', 'post-smtp-office365' ), 'https://portal.azure.com/#blade/Microsoft_AAD_IAM/ActiveDirectoryMenuBlade/RegisteredApps', 'https://portal.azure.com/#blade/Microsoft_AAD_IAM/ActiveDirectoryMenuBlade/RegisteredApps' ) );
    }


    public function api_key_callback() {
        $app_id = isset( $this->options[ Transport::OPTION_APP_ID ] ) ? $this->options[ Transport::OPTION_APP_ID ]: '';
        printf( '<input type="password" autocomplete="off" id="' . self::OPTION_APP_ID . '" name="postman_options[' . self::OPTION_APP_ID . ']" value="%s" size="60" class="required" placeholder="%s"/>', null !== $app_id ? esc_attr( \PostmanUtils::obfuscatePassword( base64_decode( $app_id ) ) ) : '', __( 'Required', 'post-smtp-office365' ) );
        print '<input type="button" id="toggle' . self::OPTION_APP_ID . '" value="Show Password" class="button button-secondary" style="visibility:hidden" />';
    }

    public function secret_key_callback() {
        $app_password = isset( $this->options[ Transport::OPTION_APP_PASSWORD ] ) ? $this->options[ Transport::OPTION_APP_PASSWORD ]: '';
        printf( '<input type="password" autocomplete="off" id="' . self::OPTION_APP_PASSWORD . '" name="postman_options[' . self::OPTION_APP_PASSWORD . ']" value="%s" size="60" class="required" placeholder="%s"/>', null !== $app_password ? esc_attr( \PostmanUtils::obfuscatePassword( base64_decode( $app_password )  ) ) : '', __( 'Required', 'post-smtp-office365' ) );
        print '<input type="button" id="toggle' . self::OPTION_APP_PASSWORD . '" value="Show Password" class="button button-secondary" style="visibility:hidden" />';
    }


    /**
     * Prints the Redirect URI
     * 
     * @since 1.0.2
     * @version 1.0
     */
    public function redirect_uri() {

        printf( 
            '<input type="text" disabled id="psses-redirect-uri" value="%s" size="60" />', 
            esc_attr( site_url() . '/wp-admin/' ) 
        );

    }

    /**
     */
    public function registerStylesAndScripts() {
        // register the stylesheet and javascript external resources
        $pluginData = apply_filters( 'postman_get_plugin_metadata', null );
        $slug = self::SLUG;
        wp_register_script( "post_smtp_{$slug}", plugins_url( 'assets/js/script.js', \Post_Smtp_Office365::FILE ), array(
            \PostmanViewController::JQUERY_SCRIPT,
            'jquery_validation',
            \PostmanViewController::POSTMAN_SCRIPT
        ), $pluginData ['version'], true );
    }

    /**
     */
    public function enqueueScript() {
        $slug = self::SLUG;
        wp_enqueue_script( "post_smtp_{$slug}" );
    }

    /**
     * Print Wizard Settings
     */
    public function printWizardAuthenticationStep() {
        print '<section class="wizard_office365">';
        $this->printAuthSectionInfo();
        printf( '<label for="' . self::OPTION_APP_ID . '">%s</label>', __( 'Application (client) ID', 'post-smtp-office365' ) );
        print '<br />';
        print $this->api_key_callback();
        printf( '<label for="' . self::OPTION_APP_PASSWORD . '">%s</label>', __( 'Value (APP Secret)', 'post-smtp-office365' ) );
        print '<br />';
        print $this->secret_key_callback();
        printf( '<label for="psses-redirect-uri">%s</label>', __( 'Redirect URI', 'post-smtp-office365' ) );
        print '<br />';
        $this->redirect_uri();
        print '<br />';
        print $this->documentation();
        print '</section>';
    }
	
    /**
     * Returns Logo URL 
     * 
     * @since 1.0
     * @version 1.0
     */
	public function getLogoURL() {
		return PSO365_ASSETS . 'images/logo.png';
	}

    /**
     * Show Video and documentation to user on wizard
     * 
     * @since 1.0.1
     * @version 1.0 
     */
    public function documentation() {

        $content = '
        <div class="pso365-documentation">
            <div>
                <iframe width="300" height="200" src="https://www.youtube.com/embed/ze4mMraEvwQ" title="YouTube video player" frameborder="0" allow="accelerometer; autoplay; clipboard-write; encrypted-media; gyroscope; picture-in-picture" allowfullscreen></iframe>
            </div>
            <div>
                <a href="https://postmansmtp.com/documentation/#configure-office-365-integration" target="_blank">Stuck in Setup?</a>
            </div>
        </div>
        ';

        return $content; 

    }


    /**
     * Checks is configured and ready or not
     * 
     * @since 1.0.2
     * @version 1.0
     */
    public function isConfiguredAndReady() {

        $isReady = false;
        $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );
        if(
            ( isset( $options[self::OPTION_APP_ID] ) && !empty( $options[self::OPTION_APP_ID] ) ) 
            && 
            ( isset( $options[self::OPTION_APP_PASSWORD] ) && !empty( $options[self::OPTION_APP_PASSWORD] ) )
            &&
            ( $this->has_granted() )
        ) {
            $isReady = true;
        }

        return $isReady;

    }


    /**
     * Checks is granted or not
     * 
     * @since 1.0.2
     * @version 1.0
     */
    public function has_granted() {

        $has_granted = true;
        $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );
        $config = get_option( \Post_Smtp_Office365::OAUTH_OPTIONS );

        if( 
            empty( $config['refresh_token'] ) 
            && 
            ( isset( $options[self::OPTION_APP_ID] ) && !empty( $options[self::OPTION_APP_ID] ) ) 
            && 
            ( isset( $options[self::OPTION_APP_PASSWORD] ) && !empty( $options[self::OPTION_APP_PASSWORD] ) )
        ) {
            $has_granted = false;
        }

        return $has_granted;

    }


    /**
	 * Returns the HTML of not granted
	 * 
	 * @since 1.0.2
	 * @version 1.0
	 */
    public function get_not_granted_notice() {

        $options = get_option( \PostmanOptions::POSTMAN_OPTIONS );
        $config = get_option( \Post_Smtp_Office365::OAUTH_OPTIONS );
        
        $oauthClient = (new \Post_Smtp_Office365())->get_office365_configuration();

        $PostmanClient = new \OAuthOffice365( $oauthClient );
        // Generate the auth URL
        $state = get_transient( \Post_Smtp_Office365::STATE );
        if ( $state === false ) {
            $state = set_transient( \Post_Smtp_Office365::STATE, bin2hex(random_bytes( 32 / 2 )), 5 * MINUTE_IN_SECONDS );
        }

        $authorizationUrl = $PostmanClient->getOffice365AuthURL( array( 'state' => $state ) );

        return array(
			'message'	=> __( 'You have configured OAuth 2.0 authentication, but have not received permission to use it.', 'post-smtp-office365' ),
			'url_text'	=> __( 'Grant Office365 Permission', 'post-smtp-office365' ),
			'url'		=> $authorizationUrl
		);

    }
}
