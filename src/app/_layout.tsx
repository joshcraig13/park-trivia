import { Stack } from "expo-router";

// The root layout wraps every screen in the app.
// A Stack is the standard mobile navigation: new screens slide on top of old ones.
export default function RootLayout() {
  return (
    <Stack
      screenOptions={{
        title: "Park Trivia", // also used as the browser tab title on the web
        headerShown: false, // hide the top bar; the home screen shows its own title
      }}
    />
  );
}
