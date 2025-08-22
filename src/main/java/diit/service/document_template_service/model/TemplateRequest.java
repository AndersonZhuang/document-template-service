package diit.service.document_template_service.model;

public class TemplateRequest {

    private UserInfo user;
    private OrderInfo order;

    public TemplateRequest() {}

    public TemplateRequest(UserInfo user, OrderInfo order) {
        this.user = user;
        this.order = order;
    }

    public UserInfo getUser() {
        return user;
    }

    public void setUser(UserInfo user) {
        this.user = user;
    }

    public OrderInfo getOrder() {
        return order;
    }

    public void setOrder(OrderInfo order) {
        this.order = order;
    }

    public static class UserInfo {
        private String name;
        private String email;

        public UserInfo() {}

        public UserInfo(String name, String email) {
            this.name = name;
            this.email = email;
        }

        public String getName() {
            return name;
        }

        public void setName(String name) {
            this.name = name;
        }

        public String getEmail() {
            return email;
        }

        public void setEmail(String email) {
            this.email = email;
        }
    }

    public static class OrderInfo {
        private String number;
        private Double amount;
        private String date;

        public OrderInfo() {}

        public OrderInfo(String number, Double amount, String date) {
            this.number = number;
            this.amount = amount;
            this.date = date;
        }

        public String getNumber() {
            return number;
        }

        public void setNumber(String number) {
            this.number = number;
        }

        public Double getAmount() {
            return amount;
        }

        public void setAmount(Double amount) {
            this.amount = amount;
        }

        public String getDate() {
            return date;
        }

        public void setDate(String date) {
            this.date = date;
        }
    }
}
