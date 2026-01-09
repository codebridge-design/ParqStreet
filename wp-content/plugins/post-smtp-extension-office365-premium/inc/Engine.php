<?php

namespace Office365PostSMTP;

if ( ! defined( 'ABSPATH' ) ) {
    exit; // Exit if accessed directly
}

class Engine implements \PostmanMailEngine {

    // logger for all concrete classes - populate with setLogger($logger)
    protected $logger;

    // the result
    private $transcript;

    /**
     *
     * @param mixed $senderEmail
     * @param mixed $accessToken
     */
    function __construct() {
        // create the logger
        $this->logger = new \PostmanLogger( get_class( $this ) );
    }

    /**
     * (non-PHPdoc)
     *
     * @see PostmanSmtpEngine::send()
     */
    public function send( \PostmanMessage $message ) {
        $tokenCache = new TokenCache;

        $access_token = $tokenCache->getAccessToken();

        $body = $this->get_email_payload( $message );
        
        // send the message
        if ($this->logger->isDebug()) {
            $this->logger->debug('Sending mail');
        }

        // Try to send the message.
        try {
            
            $response = wp_remote_request( 'https://graph.microsoft.com/v1.0/me/sendMail', [
                'method' => 'POST',
                'headers' => [
                    'Authorization' => 'Bearer '. $access_token,
                    'Content-Type' => 'application/json'
                ],
                'body' => json_encode( $body )
            ] );

            if ($this->logger->isInfo()) {
                $this->logger->info(sprintf('Message %d accepted for delivery', PostmanState::getInstance()->getSuccessfulDeliveries() + 1));
            }

            $response_code              = wp_remote_retrieve_response_code( $response );
            $response_message           = wp_remote_retrieve_response_message( $response );
            $response_body = $result    = wp_remote_retrieve_body( $response );

            if( $response_code >= 300 ) {
                $result = "Code: {$response_code}, Message: {$response_message}, Body: {$response_body}";
                throw new \Exception( $result );
            }

            $this->transcript = print_r($result, true);
            $this->transcript .= \PostmanModuleTransport::RAW_MESSAGE_FOLLOWS;
            $this->transcript .= print_r($result, true);

        } catch (\Exception $error) {
            $this->transcript = $error->getMessage();
            $this->transcript .= \PostmanModuleTransport::RAW_MESSAGE_FOLLOWS;
            $this->transcript .= print_r($message, true);
            throw $error;

            $result = array();

        }
    }
    
    /**
     * @param $email
     * @param PostmanMessage $message
     */
    private function addAttachmentsToMail( $payload, $message ) {
        $attachments = $message->getAttachments();
        if ( ! is_array( $attachments ) ) {
            // WordPress may a single filename or a newline-delimited string list of multiple filenames
            $attArray = explode( PHP_EOL, $attachments );
        } else {
            $attArray = $attachments;
        }

        foreach ( $attArray as $file ) {
            if ( ! empty( $file ) ) {
                $this->logger->debug( 'Adding attachment: ' . $file );

                $payload['Message']['Attachments'][] = array(
                    '@odata.type' => '#microsoft.graph.fileAttachment',
                    'name' => basename( $file ),
                    'ContentBytes' => base64_encode( file_get_contents($file ) ),
                );
            }
        }

        return $payload;
    }

    // return the SMTP session transcript
    public function getTranscript() {
        return $this->transcript;
    }
    
    /**
     * get_email_payload
     *
     * @return void
     */
    private function get_email_payload( $message ) {
        $payload = array();

        if ( $sender = $message->getFromAddress() ) {
            $payload['Message']['sender']['EmailAddress']['Address'] = $sender->getEmail();
            $payload['Message']['from']['EmailAddress']['Address'] = $sender->getEmail();
        }

        if( $subject = $message->getSubject() ) {
            $payload['Message']['Subject'] = $subject;
        }

        if ( $body = $message->getBody() ) {
            $payload['Message']['Body']['ContentType'] = 'HTML';
            $payload['Message']['Body']['Content'] = $body;
        }

        foreach ( (array)$message->getToRecipients() as $recipient ) {
            $payload['Message']['ToRecipients'][]['EmailAddress']['Address'] = $recipient->getEmail();
        }

        foreach ( (array)$message->getCcRecipients() as $recipient ) {
            $payload['Message']['ccRecipients'][]['EmailAddress']['Address'] = $recipient->getEmail();
        }

        foreach ( (array)$message->getBccRecipients() as $recipient ) {
            $payload['Message']['bccRecipients'][]['EmailAddress']['Address'] = $recipient->getEmail();
        }

        $replyTo = $message->getReplyTo();

        if ( isset( $replyTo ) ) {
        	$reply_to_name = $replyTo->getName() ? $replyTo->getName() : '';
            if( $replyTo->getEmail() ) {
            	$payload['Message']['replyTo'][]['EmailAddress'] = array(
                	'Address'	=>	$replyTo->getEmail(),
                    'Name'		=>	$reply_to_name
                );
            }
        }

        foreach ( $message->getHeaders() as $header ) {
			
			$compatible_header = pso365_compatible_header( $header['name'] );
			
            $payload['Message']['internetMessageHeaders'][] = array(
                'name' => $compatible_header,
                'value' => $header['content'],
            );
        }

        $payload['Message']['internetMessageId'] = $message->getMessageId();

        $payload = $this->addAttachmentsToMail( $payload, $message );

        $payload['SaveToSentItems'] = true;

        return $payload;
    }
}