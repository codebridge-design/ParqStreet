(function($){

    // define the class
    var PostmanOffice365 = function() {

    }

    // behavior for handling the user's transport change
    PostmanOffice365.prototype.handleTransportChange = function(transportName) {
        if (transportName == 'office365_api') {
            hide('div.transport_setting');
            hide('div.authentication_setting');
            show('div#office365_settings');
        }
    }

    // behavior for handling the wizard configuration from the
    // server (after the port test)
    PostmanOffice365.prototype.handleConfigurationResponse = function(response) {
        var transportName = response.configuration.transport_type;
        if (transportName == 'office365_api') {
            show('section.wizard_office365');
        } else {
            hide('section.wizard_office365');
        }
    }

    // add this class to the global transports
    var transport = new PostmanOffice365();
    transports.push(transport);

    // since we are initialize the screen, check if needs to be modded by this
    // transport
    var transportName = jQuery('select#input_transport_type').val();
    transport.handleTransportChange(transportName);

})(jQuery)