import * as React from "react";
import {
  makeStyles,
  shorthands,
  tokens,
  Text,
  Card,
  CardHeader,
  Button,
} from "@fluentui/react-components";
import { Home24Regular } from "@fluentui/react-icons";

export interface AppProps {
  title: string;
}

const useStyles = makeStyles({
  container: {
    display: "flex",
    flexDirection: "column",
    alignItems: "center",
    ...shorthands.padding(tokens.spacingVerticalXXL, tokens.spacingHorizontalXL),
    height: "100vh",
    backgroundColor: tokens.colorNeutralBackground1,
  },
  card: {
    maxWidth: "100%",
    ...shorthands.margin(tokens.spacingVerticalL, "0"),
  },
  header: {
    display: "flex",
    alignItems: "center",
    ...shorthands.gap(tokens.spacingHorizontalM),
  },
  content: {
    ...shorthands.padding(tokens.spacingVerticalL),
    textAlign: "center",
  },
  welcomeText: {
    fontSize: tokens.fontSizeBase400,
    color: tokens.colorNeutralForeground1,
    ...shorthands.margin(tokens.spacingVerticalM, "0"),
  },
  button: {
    ...shorthands.margin(tokens.spacingVerticalM, "0"),
  },
});

const App: React.FunctionComponent<AppProps> = (props) => {
  const styles = useStyles();
  const [message, setMessage] = React.useState("Hello, world!");

  const handleButtonClick = async () => {
    try {
      await Office.context.document.setSelectedDataAsync("Hello from ISTA Add-in!");
      setMessage("Text inserted into slide!");
    } catch (error) {
      setMessage("Error inserting text");
      console.error(error);
    }
  };

  return (
    <div className={styles.container}>
      <Card className={styles.card}>
        <CardHeader
          header={
            <div className={styles.header}>
              <Home24Regular />
              <Text weight="semibold" size={500}>
                {props.title}
              </Text>
            </div>
          }
        />
        <div className={styles.content}>
          <Text className={styles.welcomeText} size={400}>
            {message}
          </Text>
          <Button
            className={styles.button}
            appearance="primary"
            onClick={handleButtonClick}
          >
            Insert Text
          </Button>
        </div>
      </Card>
    </div>
  );
};

export default App;