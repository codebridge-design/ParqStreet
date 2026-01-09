<?php 

/**
* Make header compatible with Office365
*
* @since 1.0
* @version 1.0
*/
function pso365_compatible_header( $header ) {
	
	if( substr( $header, 0, 2 ) !== "X-" ) {
		$header = "X-{$header}";
	}
	
	return $header;
}