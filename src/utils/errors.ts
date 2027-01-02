/** Keeps the errors of event handlers during a change of the table, so that the change completes before they go on. */
export class Errors {
    private readonly errors: unknown[] = [];

    /** Run a part of the change, and keep its error. */
    run(part: () => void) {
        try {
            part();
        } catch (error) {
            this.keep(error);
        }
    }

    /** Keep an error. */
    keep(error: unknown) {
        this.errors.push(error);
    }

    /** At the end of the change: throw the first error. */
    throwFirst() {
        if (this.errors.length) {
            throw this.errors[0];
        }
    }
}
