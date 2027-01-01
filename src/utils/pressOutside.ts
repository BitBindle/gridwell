/** The start of the last touch, as the time stamp of its event. */
let lastTouch = -Infinity;

/** Keep the time of a touch, before the touch reaches a control. */
export function noteTouch(event: Event) {
    lastTouch = event.timeStamp;
}

/**
 * Call a function at each press or touch outside of a control, until the returned function is called. After a touch, the browser
 * sends a mousedown too. A control that this touch opened gets no call for it.
 * @param isInside - Whether an element of the path of the event belongs to the control.
 * @param onPress - The function.
 */
export function onPressOutside(isInside: (path: EventTarget[]) => boolean, onPress: () => void) {
    const opening = lastTouch;
    function press(event: Event) {
        const isOpening = event.type === 'mousedown' && lastTouch === opening && event.timeStamp - opening < 1000;
        if (!isOpening && !isInside(event.composedPath())) {
            onPress();
        }
    }
    document.addEventListener('mousedown', press, true);
    document.addEventListener('touchstart', press, true);
    return () => {
        document.removeEventListener('mousedown', press, true);
        document.removeEventListener('touchstart', press, true);
    };
}
