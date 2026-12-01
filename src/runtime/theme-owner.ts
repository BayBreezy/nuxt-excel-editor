/**
 * Univer writes the active palette to :root for menus and dialogs portaled to
 * <body>. The editor the user last touched owns that palette.
 */
export const themeOwner: { current: object | undefined } = { current: undefined }
