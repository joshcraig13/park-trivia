import { StyleSheet, Text, View } from "react-native";

// The home screen. Expo Router shows this file at the app's start ("/").
export default function HomeScreen() {
  return (
    <View style={styles.container}>
      <Text style={styles.title}>Park Trivia</Text>
      <Text style={styles.subtitle}>Coming soon.</Text>
    </View>
  );
}

// Styles live in one object at the bottom, which is the usual React Native pattern.
const styles = StyleSheet.create({
  container: {
    flex: 1, // fill the whole screen
    alignItems: "center", // center left-to-right
    justifyContent: "center", // center top-to-bottom
    backgroundColor: "#ffffff",
  },
  title: {
    fontSize: 32,
    fontWeight: "bold",
    color: "#1f4d2b", // a forest green
  },
  subtitle: {
    marginTop: 8,
    fontSize: 18,
    color: "#555555",
  },
});
