import './bootstrap';
import React from 'react';
import { createRoot } from 'react-dom/client';
import { createInertiaApp } from '@inertiajs/inertia-react';
import { InertiaProgress } from '@inertiajs/progress';

const pages = import.meta.glob('./Pages/**/*.jsx');

createInertiaApp({
	resolve: name => pages[`./Pages/${name}.jsx`]().then(module => module.default),
	setup({ el, App, props }) {
		createRoot(el).render(React.createElement(App, props));
	},
});

InertiaProgress.init();
