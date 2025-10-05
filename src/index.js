import Interface from './interface.vue';

export default {
	id: 'file-preview',
	name: 'File Preview',
	description: 'Preview single file.',
	icon: 'text_fields',
	component: Interface,
	types: ['string'],
	group: 'standard',
	options: () => {
    return [{
      field: 'fileField',
      name: 'File Field',
      type: 'string',
      meta: {
        width: 'full',
        interface: 'input',
        required: true, 
        options: {
          placeholder: 'Please enter table height',
        }
      }
    },
    {
      field: 'fileTable',
      name: 'File Table',
      type: 'string',
      meta: {
        width: 'full',
        interface: 'input',
        required: true, 
        options: {
          placeholder: 'Please enter table name',
        }
      }
    },
    {
      field: 'assetsToken',
      name: 'Static Access Token',
      type: 'string',
      meta: {
        note: 'Static access token is appended to the assets\' URL',
        width: 'full',
        interface: 'input',
      },
    }]
	}
}

