"""Restore navigation from this browser tab; only accept currently available choices."""


def restore(st, parameter, key, options):
    params = getattr(st, 'query_params', {})
    value = params.get(parameter)
    if key not in st.session_state and value in options:
        st.session_state[key] = value


def remember(st, parameter, value):
    params = getattr(st, 'query_params', None)
    if value is not None and params is not None and params.get(parameter) != value:
        params[parameter] = value


def choice(st, widget, label, options, *, key, parameter, **kwargs):
    restore(st, parameter, key, options)
    value = widget(label, options, key=key, **kwargs)
    remember(st, parameter, value)
    return value


def report_tabs(st, parameter, labels):
    import inspect
    key = 'route_' + parameter
    restore(st, parameter, key, labels)
    if 'on_change' in inspect.signature(st.tabs).parameters:
        panels = st.tabs(labels, key=key, on_change='rerun')
        selected = next((label for label,panel in zip(labels,panels) if panel.open), None)
    else:
        selected = st.radio('Report view', labels, horizontal=True, key=key)
        panels = [st.container(key=f'{key}_{i}') for i in range(len(labels))]
        hidden = ','.join(f'.st-key-{key}_{i}' for i,label in enumerate(labels) if label != selected)
        if hidden:
            st.markdown('<style>'+hidden+'{display:none!important}</style>', unsafe_allow_html=True)
    remember(st, parameter, selected)
    return panels
